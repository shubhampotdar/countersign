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
import { HttpError, messageOf } from '../errors';
import type { DraftRow, ReviewRow, VersionRow } from '../rows';
import { plural } from '../text';
import { runChecks } from './checks';
import type { WorkflowCore } from './core';
import { validateUpload } from './files';

/** How the bytes of a new draft version were produced. */
export interface WriteInfo {
  writer: string;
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
  let base = file.main_version_id;
  if (baseVersionId !== undefined) {
    const v = records.version(baseVersionId);
    if (v.file_id !== fileId || v.draft_id)
      throw new HttpError(400, 'A draft can only start from a version of Main.');
    base = v.id;
  }
  const { id } = db.run(
    'INSERT INTO drafts (file_id, name, created_by, created_at, base_version_id, head_version_id) VALUES (?,?,?,?,?,?)',
    fileId,
    draftName,
    actor,
    db.now(),
    base,
    base,
  );
  records.event(
    'draft.started',
    actor,
    { workspace: file.workspace_id, file: fileId },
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
  const { db, records, storage } = core;
  const draft = records.draft(draftId);
  if (draft.status !== 'active')
    throw new HttpError(409, 'This draft has already been merged or closed.');
  const file = records.file(draft.file_id);
  await validateUpload(file.kind, buf, originalName);
  const blob = await storage.put(buf);
  const head = records.version(draft.head_version_id);
  if (head.blob === blob)
    throw new HttpError(409, 'This file is identical to the latest version of the draft.');
  const number =
    db.scalar('SELECT COALESCE(MAX(number),0) AS n FROM versions WHERE draft_id = ?', draftId) + 1;
  const cr = records.openCrForDraft(draftId);
  const version = db.tx(() => {
    const { id } = db.run(
      `INSERT INTO versions (file_id, draft_id, number, blob, size, parent_id, message, author_id, created_at, source, original_name, write_mode, notices)
       VALUES (?,?,?,?,?,?,?,?,?,?,?,?,?)`,
      file.id,
      draftId,
      number,
      blob,
      buf.length,
      head.id,
      message.trim() || `Version ${number}`,
      actor,
      db.now(),
      source,
      originalName ?? null,
      write?.writer ?? 'upload',
      JSON.stringify(write?.notices ?? []),
    );
    db.run('UPDATE drafts SET head_version_id = ? WHERE id = ?', id, draftId);
    if (cr) {
      db.run('UPDATE change_requests SET updated_at = ? WHERE id = ?', db.now(), cr.id);
      const scope = { workspace: file.workspace_id, file: file.id, cr: cr.id };
      records.event('cr.version_added', actor, scope, { versionId: id, number, message, source });
      if (records.workspace(file.workspace_id).dismiss_stale_approvals)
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
  scope: { workspace: number; file: number; cr: number },
  versionNumber: number,
): void {
  const { db, records } = core;
  const approvals = db.all<ReviewRow>(
    "SELECT * FROM reviews WHERE cr_id = ? AND state = 'approved' AND dismissed = 0",
    crId,
  );
  if (!approvals.length) return;
  db.run(
    "UPDATE reviews SET dismissed = 1, dismissed_reason = ?, dismissed_at = ? WHERE cr_id = ? AND state = 'approved' AND dismissed = 0",
    `Draft version ${versionNumber} was added after the approval`,
    db.now(),
    crId,
  );
  records.event('cr.approvals_dismissed', null, scope, {
    users: approvals.map((a) => a.user_id),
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
  const { records, storage } = core;
  const draft = records.draft(draftId);
  const file = records.file(draft.file_id);
  if (file.kind !== 'xlsx')
    throw new HttpError(400, 'The in-browser editor currently supports workbooks only.');
  if (!edits.length) throw new HttpError(400, 'No edits to save.');
  const buf = await storage.get(records.version(draft.head_version_id).blob);
  let written: Awaited<ReturnType<typeof applyEditsDetailed>>;
  try {
    written = await applyEditsDetailed(buf, edits);
  } catch (e) {
    // the edits name a sheet or cell that does not exist, or a formula that cannot be parsed
    throw new HttpError(400, messageOf(e));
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
  const { records, storage } = core;
  const draft = records.draft(draftId);
  const file = records.file(draft.file_id);
  if (file.kind !== 'docx') throw new HttpError(400, 'Not a document.');
  const buf = await storage.get(records.version(draft.head_version_id).blob);
  const written = await applyParagraphEdits(buf, blocks);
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
  if (records.openCrForDraft(draftId)) throw new HttpError(409, 'Close the change request first.');
  db.run("UPDATE drafts SET status = 'closed' WHERE id = ?", draftId);
  const file = records.file(draft.file_id);
  records.event(
    'draft.closed',
    actor,
    { workspace: file.workspace_id, file: file.id },
    { draftId, name: draft.name },
  );
}
