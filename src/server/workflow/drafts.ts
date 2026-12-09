/**
 * Drafts (branches) and their versions (commits). A draft starts from a
 * version of Main; each upload or in-browser edit adds a version on top. When
 * the draft has an open change request, a new version re-runs its checks and,
 * if the workspace says so, dismisses approvals given to earlier versions.
 */
import {
  applyEditsDetailed,
  applyParagraphEdits,
  type CellEdit,
  type ParagraphEdit,
} from '../../engine';
import type { DraftRow } from '../db/tables/drafts';
import type { EventScope } from '../db/tables/events';
import type { VersionRow, WriteMode } from '../db/tables/versions';
import { engineRefusal, HttpError } from '../errors';
import { plural } from '../text';
import { runChecks } from './checks';
import type { WorkflowCore } from './core';
import { validateUpload } from './files';

/** How the bytes of a new draft version were produced. */
export interface WriteInfo {
  writer: WriteMode;
  notices: string[];
}

export function startDraft(
  core: WorkflowCore,
  fileId: number,
  name: string,
  actor: string,
  baseVersionId?: number,
): DraftRow {
  const { db, records } = core;
  const file = records.file(fileId);
  const draftName = name.trim() || 'Untitled draft';
  let base = file.mainVersionId;
  if (baseVersionId !== undefined) {
    const v = records.version(baseVersionId);
    if (v.fileId !== fileId || v.draftId)
      throw new HttpError('invalid_request', 'A draft can only start from a version of Main.');
    base = v.id;
  }
  const id = db.drafts.insert({ fileId, name: draftName, createdBy: actor, baseVersionId: base });
  records.event(
    'draft.started',
    actor,
    { workspace: file.workspaceId, file: fileId },
    { draftId: id, name: draftName },
  );
  return records.draft(id);
}

export async function addDraftVersion(
  core: WorkflowCore,
  draftId: number,
  buf: Buffer,
  message: string,
  actor: string,
  source: 'upload' | 'editor',
  originalName?: string,
  write?: WriteInfo,
): Promise<VersionRow> {
  const { db, records, blobs } = core;
  const draft = records.draft(draftId);
  if (draft.status !== 'active')
    throw new HttpError('conflict', 'This draft has already been merged or closed.');
  const file = records.file(draft.fileId);
  await validateUpload(file.kind, buf, originalName);
  const blob = await blobs.put(buf);
  const head = records.version(draft.headVersionId);
  if (head.blob === blob)
    throw new HttpError('conflict', 'This file is identical to the latest version of the draft.');
  const number = db.versions.nextDraftNumber(draftId);
  const cr = records.openCrForDraft(draftId);
  const version = db.tx(() => {
    const id = db.versions.insert({
      fileId: file.id,
      draftId,
      number,
      blob,
      size: buf.length,
      parentId: head.id,
      message: message.trim() || `Version ${number}`,
      authorId: actor,
      source,
      originalName: originalName ?? null,
      writeMode: write?.writer ?? 'upload',
      notices: JSON.stringify(write?.notices ?? []),
    });
    db.drafts.setHead(draftId, id);
    if (cr) {
      db.changeRequests.touch(cr.id);
      const scope = { workspace: file.workspaceId, file: file.id, cr: cr.id };
      records.event('cr.version_added', actor, scope, { versionId: id, number, message, source });
      if (records.workspace(file.workspaceId).dismissStaleApprovals)
        dismissApprovals(core, cr.id, scope, number);
    }
    return records.version(id);
  });
  if (cr) await runChecks(core, cr.id);
  return version;
}

/** An approval is of the bytes that were reviewed: a new version makes it stale. */
function dismissApprovals(
  core: WorkflowCore,
  crId: number,
  scope: EventScope,
  versionNumber: number,
): void {
  const users = core.db.reviews.dismissApprovals(
    crId,
    `Draft version ${versionNumber} was added after the approval`,
  );
  if (!users.length) return;
  core.records.event('cr.approvals_dismissed', null, scope, {
    users,
    reason: 'A new version was added after approval.',
  });
}

/** Save cell edits made in the browser as a new draft version (workbooks). */
export async function editDraft(
  core: WorkflowCore,
  draftId: number,
  edits: CellEdit[],
  message: string,
  actor: string,
): Promise<VersionRow> {
  const { records, blobs } = core;
  const draft = records.draft(draftId);
  const file = records.file(draft.fileId);
  if (file.kind !== 'xlsx')
    throw new HttpError(
      'invalid_request',
      'The in-browser editor currently supports workbooks only.',
    );
  if (!edits.length) throw new HttpError('invalid_request', 'No edits to save.');
  const buf = await blobs.get(records.version(draft.headVersionId).blob);
  let written: Awaited<ReturnType<typeof applyEditsDetailed>>;
  try {
    written = await applyEditsDetailed(buf, edits);
  } catch (e) {
    // the engine's refusals (a sheet or cell that does not exist, a row past the end) quote only
    // what the person typed
    // anything else may quote the workbook
    throw (
      engineRefusal(e) ??
      new HttpError(
        'invalid_request',
        'The edits could not be applied to the workbook.',
        {},
        { cause: e },
      )
    );
  }
  return addDraftVersion(
    core,
    draftId,
    written.buffer,
    message || `Edited ${plural(edits.length, 'cell')} in the browser`,
    actor,
    'editor',
    undefined,
    written,
  );
}

/** Save paragraph edits made in the browser as a new draft version (documents). */
export async function editDocDraft(
  core: WorkflowCore,
  draftId: number,
  blocks: ParagraphEdit[],
  message: string,
  actor: string,
): Promise<VersionRow> {
  const { records, blobs } = core;
  const draft = records.draft(draftId);
  const file = records.file(draft.fileId);
  if (file.kind !== 'docx') throw new HttpError('invalid_request', 'Not a document.');
  const buf = await blobs.get(records.version(draft.headVersionId).blob);
  let written: Buffer;
  try {
    written = await applyParagraphEdits(buf, blocks);
  } catch (e) {
    // a paragraph the document does not have, or a table; anything else may quote the document
    throw (
      engineRefusal(e) ??
      new HttpError(
        'invalid_request',
        'The edits could not be applied to the document.',
        {},
        { cause: e },
      )
    );
  }
  return addDraftVersion(
    core,
    draftId,
    written,
    message || `Edited ${plural(blocks.length, 'paragraph')} in the browser`,
    actor,
    'editor',
  );
}

export function closeDraft(core: WorkflowCore, draftId: number, actor: string): void {
  const { db, records } = core;
  const draft = records.draft(draftId);
  if (records.openCrForDraft(draftId))
    throw new HttpError('conflict', 'Close the change request first.');
  db.drafts.setStatus(draftId, 'closed');
  const file = records.file(draft.fileId);
  records.event(
    'draft.closed',
    actor,
    { workspace: file.workspaceId, file: file.id },
    { draftId, name: draft.name },
  );
}
