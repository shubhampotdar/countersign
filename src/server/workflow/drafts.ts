/**
 * Drafts (branches) and their versions (commits). A draft starts from a
 * version of Main; each upload or in-browser edit adds a version on top. When
 * the draft has an open change request, a new version re-runs its checks and,
 * if the workspace says so, dismisses approvals given to earlier versions.
 */
import { lineage, marksFor } from './lineage';
import { recalcOnOpenNotices } from './recalc-on-open';
import { settle, stillAllowed } from '../work/request-context';
import { actorOf } from '../auth/actor';
import { decide } from '../auth/policy';
import type { CellEdit, ParagraphEdit } from '../../engine';
import type { DraftRow } from '../db/tables/drafts';
import type { EventScope } from '../db/tables/events';
import type { VersionRow, WriteMode } from '../db/tables/versions';
import { HttpError } from '../errors';
import { plural } from '../text';
import { checksAfterCommit } from './checks';
import type { WorkflowCore } from './core';
import { type Content, type StoredContent, storeContent } from './files';

/** How the bytes of a new draft version were produced. */
export interface WriteInfo {
  writer: WriteMode;
  notices: string[];
  /** cells written with their old value: the file read back does not know them */
  notRecalculated?: string[];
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

/** Add an uploaded file to a draft as its next version, once it is checked and stored. */
export async function addDraftVersion(
  core: WorkflowCore,
  draftId: number,
  content: Content,
  message: string,
  actor: string,
  source: 'upload' | 'editor',
  originalName?: string,
  /** the draft's newest version when the person started; by default, when this starts */
  headVersionId?: number,
): Promise<VersionRow> {
  const draft = startingHead(core, draftId, headVersionId);
  const file = core.records.file(draft.fileId);
  // an upload keeps to the file's kind (its extension's content type); the engine's own writes do already
  const keeps = originalName ? { name: file.name, isNew: false } : undefined;
  const stored = await storeContent(core, file.kind, content, originalName, keeps);
  return addStoredVersion(core, draftId, stored, message, actor, source, draft.headVersionId, {
    originalName,
  });
}

/**
 * The draft, refused unless it is active and, when the request names the
 * version it started from, that is still the newest.
 */
export function startingHead(
  core: WorkflowCore,
  draftId: number,
  headVersionId?: number,
): DraftRow {
  const draft = core.records.draft(draftId);
  if (draft.status !== 'active')
    throw new HttpError('conflict', 'This draft has already been merged or closed.', {
      reason: 'draft_not_active',
    });
  if (headVersionId !== undefined && headVersionId !== draft.headVersionId) moved();
  return draft;
}

function moved(): never {
  throw new HttpError(
    'conflict',
    'Another version was added to this draft since you started, so this was not saved. Open the newest version and make the change again.',
    { reason: 'head_moved' },
  );
}

/** A draft started by the write that adds its first version. */
export interface NewDraft {
  fileId: number;
  name: string;
  baseVersionId: number;
}

/**
 * Add a file already stored and checked to a draft as its next version, on
 * top of `expectedHead`: if another version arrived since the bytes were
 * made from it, nothing is saved (409), so no version is written over.
 */
export async function addStoredVersion(
  core: WorkflowCore,
  /** the draft, or the one to start for it, in the same transaction */
  into: number | NewDraft,
  { blob, size }: StoredContent,
  message: string,
  actor: string,
  source: 'upload' | 'editor',
  expectedHead: number,
  {
    originalName,
    write,
    descendsFrom,
    alsoInWrite,
  }: {
    originalName?: string;
    write?: WriteInfo;
    /** the version the bytes were made from, when not the draft's head (a returned copy) */
    descendsFrom?: number;
    /**
     * More of the same write, last in its transaction: what it returns is the
     * request's answer (`settle`). Without it, the answer is the version.
     */
    alsoInWrite?: (version: VersionRow) => unknown;
  } = {},
): Promise<VersionRow> {
  const { db, records } = core;
  let crId: number | null = null;
  const kind = records.file(
    typeof into === 'number' ? records.draft(into).fileId : into.fileId,
  ).kind;
  const named = records.version(descendsFrom ?? expectedHead);
  // an upload descends from the version the route names and from the one its stamp names; the
  // engine's own write, from the head it was written on
  const parents = write ? [named] : await lineage(core, kind, blob, named);
  const read = [
    ...(await core.results.of('notices', { kind, blob })),
    ...(await recalcOnOpenNotices(core, kind, blob, parents, write !== undefined)),
  ];
  // the writer's list, and the parents' marks the evidence does not clear (work/tasks/marks.ts)
  const notRecalculated = await marksFor(core, kind, blob, parents, write?.notRecalculated);
  const version = db.tx(() => {
    // read, checked and written in one transaction: nothing can come between
    stillAllowed();
    const draftId =
      typeof into === 'number'
        ? into
        : startDraft(core, into.fileId, into.name, actor, into.baseVersionId).id;
    const draft = startingHead(core, draftId, expectedHead);
    mayAddVersion(core, draft, actor);
    const file = records.file(draft.fileId);
    const head = records.version(draft.headVersionId);
    if (head.blob === blob)
      throw new HttpError(
        'conflict',
        'This file is identical to the latest version of the draft.',
        {
          reason: 'unchanged',
        },
      );
    const number = db.versions.nextDraftNumber(draftId);
    // the draft's change request, open or closed: a version added while it is closed is on its
    // timeline too, and whether approvals still count is worked out from the versions (approvals.ts)
    const cr = db.changeRequests.latestOfDraft(draftId);
    crId = cr?.status === 'open' ? cr.id : null;
    const id = db.versions.insert({
      fileId: file.id,
      draftId,
      number,
      blob,
      size,
      parentId: head.id,
      message: message.trim() || `Version ${number}`,
      authorId: actor,
      source,
      originalName: originalName ?? null,
      writeMode: write?.writer ?? 'upload',
      notices: JSON.stringify([...new Set([...read, ...(write?.notices ?? [])])]),
      notRecalculated: JSON.stringify(notRecalculated),
    });
    db.drafts.setHead(draftId, id);
    if (cr) {
      db.changeRequests.touch(cr.id);
      const scope = { workspace: file.workspaceId, file: file.id, cr: cr.id };
      records.event('cr.version_added', actor, scope, { versionId: id, number, message, source });
      // the setting is about the author's own new versions: what someone else adds was not approved
      if (records.workspace(file.workspaceId).dismissStaleApprovals || actor !== cr.authorId)
        dismissApprovals(core, cr.id, scope, number);
    }
    const added = records.version(id);
    settle(alsoInWrite ? alsoInWrite(added) : added);
    return added;
  });
  if (crId !== null) await checksAfterCommit(core, crId);
  return version;
}

/**
 * Refuse `actor` a new version of `draft` unless they may add one: the one rule
 * for every way a version arrives (an upload, either editor, a returned copy).
 * Its author may; anyone else needs what changing someone else's draft needs,
 * and is told so in the route's own words. Checked in the writing transaction.
 */
export function mayAddVersion(core: WorkflowCore, draft: DraftRow, actor: string): void {
  const workspace = core.records.workspace(core.records.file(draft.fileId).workspaceId);
  const refusal = decide(actorOf(core.db, actor), 'contribute', {
    type: 'workspace',
    id: workspace.id,
    onlyOwnersMerge: workspace.onlyOwnersMerge,
    authorId: draft.createdBy,
  });
  if (refusal?.hidden) throw new HttpError('not_found', 'Draft not found');
  if (refusal) throw new HttpError('forbidden', refusal.reason);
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
  headVersionId?: number,
): Promise<VersionRow> {
  const { records } = core;
  const draft = startingHead(core, draftId, headVersionId);
  const file = records.file(draft.fileId);
  if (file.kind !== 'xlsx')
    throw new HttpError(
      'invalid_request',
      'The in-browser editor currently supports workbooks only.',
    );
  if (!edits.length) throw new HttpError('invalid_request', 'No edits to save.');
  // the engine refuses an edit naming a sheet or cell the workbook lacks, quoting only what was typed
  const blob = records.version(draft.headVersionId).blob;
  const written = await core.engine.run('editCells', { blob, edits });
  return addStoredVersion(
    core,
    draftId,
    written,
    message || `Edited ${plural(edits.length, 'cell')} in the browser`,
    actor,
    'editor',
    draft.headVersionId,
    { write: written },
  );
}

/** Save paragraph edits made in the browser as a new draft version (documents). */
export async function editDocDraft(
  core: WorkflowCore,
  draftId: number,
  blocks: ParagraphEdit[],
  message: string,
  actor: string,
  headVersionId?: number,
): Promise<VersionRow> {
  const { records } = core;
  const draft = startingHead(core, draftId, headVersionId);
  const file = records.file(draft.fileId);
  if (file.kind !== 'docx') throw new HttpError('invalid_request', 'Not a document.');
  const blob = records.version(draft.headVersionId).blob;
  const written = await core.engine.run('editParagraphs', { blob, blocks });
  return addStoredVersion(
    core,
    draftId,
    written,
    message || `Edited ${plural(blocks.length, 'paragraph')} in the browser`,
    actor,
    'editor',
    draft.headVersionId,
    { write: written },
  );
}

export function closeDraft(core: WorkflowCore, draftId: number, actor: string): void {
  const { db, records } = core;
  // closed or merged already: by someone else, or by this request asked twice
  const draft = startingHead(core, draftId);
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
