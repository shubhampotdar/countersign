/**
 * Change requests (pull requests): opening one on a draft, reviewers,
 * reviews, comment threads, closing and reopening. Merging is in merge.ts.
 */
import { OWN_REVIEW } from '../auth/policy';
import { settle, stillAllowed } from '../work/request-context';
import type { Anchor, FileKind } from '../../engine';
import { MAX_MENTIONS, mentionsIn } from '../../shared/api/common';
import { HttpError } from '../errors';
import type { ChangeRequestRow } from '../db/tables/change-requests';
import type { CommentRow } from '../db/tables/comments';
import type { ReviewState } from '../db/tables/reviews';
import { checksAfterCommit } from './checks';
import type { WorkflowCore } from './core';
import { rowKeysId } from '../../shared/api/files';
import { rowKeysInUse } from './comparisons';
import { changedSinceShown, mustReview } from './files';
import { WORKSPACE_ACTIONS } from '../auth/policy';

/** Shown in the activity feed for a new comment. */
const COMMENT_EXCERPT_LENGTH = 140;

export async function openChangeRequest(
  core: WorkflowCore,
  draftId: number,
  title: string,
  description: string,
  reviewers: string[],
  actor: string,
): Promise<ChangeRequestRow> {
  const { db, records } = core;
  const draft = records.draft(draftId);
  if (draft.status !== 'active')
    throw new HttpError('conflict', 'This draft is no longer active.', {
      reason: 'draft_not_active',
    });
  if (draft.headVersionId === draft.baseVersionId)
    throw new HttpError(
      'invalid_request',
      'Add at least one version to the draft before asking for review.',
    );
  if (records.openCrForDraft(draftId))
    throw new HttpError('conflict', 'This draft already has an open change request.', {
      reason: 'already_exists',
    });
  if (!title.trim()) throw new HttpError('invalid_request', 'Give the change request a title.');
  const file = records.file(draft.fileId);
  const number = db.changeRequests.nextNumber(file.workspaceId);
  for (const reviewer of reviewers) mustReview(core, file.workspaceId, reviewer, 'reviewers');
  // the file's default reviewers are asked too (D21), those who may still review
  const defaults = db.defaultReviewers
    .of(file.id)
    .filter((id) => mayReview(core, file.workspaceId, id));
  const invited = [...new Set([...reviewers, ...defaults])].filter((r) => r !== actor);
  const crId = oneOpen(() =>
    db.tx(() => {
      const id = db.changeRequests.insert({
        number,
        workspaceId: file.workspaceId,
        fileId: file.id,
        draftId,
        title: title.trim(),
        description: description.trim(),
        authorId: actor,
      });
      for (const reviewer of invited) db.reviewers.add(id, reviewer);
      records.event(
        'cr.opened',
        actor,
        { workspace: file.workspaceId, file: file.id, cr: id },
        { title: title.trim(), reviewers: invited },
      );
      settle(records.cr(id));
      return id;
    }),
  );
  await checksAfterCommit(core, crId);
  return records.cr(crId);
}

/** Whether a person may be asked to review in a workspace. */
function mayReview(core: WorkflowCore, workspaceId: number, userId: string): boolean {
  const role = core.db.members.roleOf(workspaceId, userId);
  return role !== null && WORKSPACE_ACTIONS.review.includes(role);
}

/**
 * Choose who is asked to review every change request opened on a file from
 * now on (D21). Each must be a member who may review.
 */
export function setDefaultReviewers(
  core: WorkflowCore,
  fileId: number,
  reviewers: readonly string[],
  actor: string,
  /** the list being replaced, as it was shown: refused if it changed since */
  shown?: readonly string[],
): string[] {
  const { db, records } = core;
  const file = records.file(fileId);
  for (const [i, reviewer] of reviewers.entries())
    mustReview(core, file.workspaceId, reviewer, `reviewers.${i}`);
  db.tx(() => {
    stillAllowed();
    if (shown && !sameSet(shown, db.defaultReviewers.of(fileId)))
      changedSinceShown('The file’s default reviewers');
    db.defaultReviewers.set(fileId, reviewers);
    records.event(
      'file.default_reviewers',
      actor,
      { workspace: file.workspaceId, file: fileId },
      { reviewers: [...new Set(reviewers)] },
    );
  });
  return db.defaultReviewers.of(fileId);
}

/** Replace the requested reviewers. The author cannot review their own request. */
export function setReviewers(
  core: WorkflowCore,
  crId: number,
  reviewers: string[],
  actor: string,
  /** the list being replaced, as it was shown: refused if it changed since */
  shown?: readonly string[],
): void {
  const { db, records } = core;
  const cr = records.cr(crId);
  for (const reviewer of reviewers) mustReview(core, cr.workspaceId, reviewer, 'reviewers');
  db.tx(() => {
    const before = new Set(db.reviewers.of(crId));
    if (shown && !sameSet(shown, [...before])) changedSinceShown('The reviewers');
    const after = [...new Set(reviewers)].filter((r) => r !== cr.authorId);
    db.reviewers.clear(crId);
    for (const reviewer of after) db.reviewers.add(crId, reviewer);
    records.event(
      'cr.reviewers',
      actor,
      { workspace: cr.workspaceId, file: cr.fileId, cr: crId },
      // `users`: those newly asked, who alone are told
      { reviewers: after, users: after.filter((r) => !before.has(r)) },
    );
  });
}

/** The same people, in any order. */
function sameSet(a: readonly string[], b: readonly string[]): boolean {
  const left = new Set(a);
  const right = new Set(b);
  return left.size === right.size && [...left].every((x) => right.has(x));
}

/** Approve or request changes. The review is bound to the exact bytes of the head version. */
export function review(
  core: WorkflowCore,
  crId: number,
  state: ReviewState,
  body: string,
  actor: string,
  /** the draft version the reviewer looked at; it must still be the newest, so it is required */
  versionId: number,
): void {
  const { db, records } = core;
  const cr = records.cr(crId);
  if (cr.status !== 'open')
    throw new HttpError('conflict', 'This change request is not open.', {
      reason: 'request_not_open',
    });
  if (cr.authorId === actor) throw new HttpError('forbidden', OWN_REVIEW);
  if (state === 'changes_requested' && !body.trim())
    throw new HttpError('invalid_request', 'Say what needs to change.');
  const draft = records.draft(cr.draftId);
  const reviewed = records.version(draft.headVersionId);
  if (versionId !== reviewed.id)
    throw new HttpError(
      'conflict',
      `There is a newer version of this draft (version ${reviewed.number}) than the one you looked at. Look at it before you ${state === 'approved' ? 'approve' : 'request changes'}.`,
      { reason: 'head_moved' },
    );
  db.reviews.insert({
    crId,
    userId: actor,
    state,
    body: body.trim(),
    versionId: reviewed.id,
    versionSha: reviewed.blob,
    // what the comparison reviewed matched rows by: an approval counts for that one alone
    rowKeys: rowKeysId(rowKeysInUse(db, cr.fileId)),
  });
  db.reviewers.add(crId, actor);
  db.changeRequests.touch(crId);
  records.event(
    state === 'approved' ? 'cr.approved' : 'cr.changes_requested',
    actor,
    { workspace: cr.workspaceId, file: cr.fileId, cr: crId },
    { body: body.trim(), versionId: draft.headVersionId },
  );
}

/**
 * Start a thread (optionally anchored to a cell or paragraph of the head
 * version) or reply to one. Replying to a resolved thread reopens it.
 */
function badAnchor(error: string, path: string, message: string): HttpError {
  return new HttpError('invalid_request', error, { fields: [{ path, message }] });
}

/**
 * Refuse an anchor of the other kind of file, or one pointing at a sheet or a
 * paragraph the version does not have: it would be stored and never shown.
 */
async function checkAnchor(
  core: WorkflowCore,
  kind: FileKind,
  blob: string,
  anchor: Anchor,
): Promise<void> {
  if (kind === 'xlsx') {
    if (anchor.sheet === undefined || anchor.block !== undefined)
      throw badAnchor('A comment on a workbook points at a cell.', 'anchor', 'must be a cell');
    const { sheets } = await core.results.of('outline', { kind, blob });
    if (!sheets.includes(anchor.sheet))
      throw badAnchor(
        `The workbook has no sheet “${anchor.sheet}”.`,
        'anchor.sheet',
        'is not a sheet of the workbook',
      );
    return;
  }
  if (anchor.block === undefined || anchor.sheet !== undefined)
    throw badAnchor(
      'A comment on a document points at a paragraph.',
      'anchor',
      'must be a paragraph',
    );
  const { paragraphs } = await core.results.of('outline', { kind, blob });
  if (anchor.block >= paragraphs)
    throw badAnchor(
      `The document has ${paragraphs} paragraphs, so there is no paragraph ${anchor.block + 1}.`,
      'anchor.block',
      'is past the last paragraph',
    );
}

export async function addComment(
  core: WorkflowCore,
  crId: number,
  body: string,
  anchor: Anchor | null,
  parentId: number | null,
  actor: string,
): Promise<CommentRow> {
  const { db, records } = core;
  const cr = records.cr(crId);
  if (!body.trim()) throw new HttpError('invalid_request', 'Comment is empty.');
  const draft = records.draft(cr.draftId);
  let threadAnchor = anchor;
  if (parentId) {
    const parent = db.comments.get(parentId);
    if (parent?.crId !== crId) throw new HttpError('not_found', 'Thread not found');
    // replies take the thread's anchor
    threadAnchor = null;
  } else if (threadAnchor) {
    const head = records.version(draft.headVersionId);
    await checkAnchor(core, records.file(cr.fileId).kind, head.blob, threadAnchor);
  }
  // one write: the comment, its thread reopened by a reply, the request touched, the event
  return db.immediate(() => {
    // a mention notifies a member, never the writer; anyone else's id is left as text
    stillAllowed();
    if (records.cr(crId).status !== cr.status)
      throw new HttpError(
        'conflict',
        'This change request changed while you wrote; look at it again.',
        { reason: records.cr(crId).status === 'open' ? 'other' : 'request_not_open' },
      );
    const mentions = mentionsIn(body)
      .filter((id) => id !== actor && db.members.get(cr.workspaceId, id))
      .slice(0, MAX_MENTIONS);
    if (parentId && db.comments.get(parentId)?.resolved) db.comments.setResolved(parentId, null);
    const id = db.comments.insert({
      crId,
      parentId,
      authorId: actor,
      body: body.trim(),
      anchor: threadAnchor ? JSON.stringify(threadAnchor) : null,
      versionId: draft.headVersionId,
      mentions,
    });
    db.changeRequests.touch(crId);
    records.event(
      parentId ? 'cr.reply' : 'cr.comment',
      actor,
      { workspace: cr.workspaceId, file: cr.fileId, cr: crId },
      {
        commentId: id,
        parentId,
        excerpt: body.trim().slice(0, COMMENT_EXCERPT_LENGTH),
        anchor: threadAnchor,
        users: mentions,
      },
    );
    const comment = db.comments.get(id);
    if (!comment) throw new Error(`Comment ${id} was not stored`);
    settle(comment);
    return comment;
  });
}

/** Resolve or reopen the thread a comment belongs to. */
export function resolveComment(
  core: WorkflowCore,
  commentId: number,
  resolved: boolean,
  actor: string,
): void {
  const { db, records } = core;
  const comment = db.comments.get(commentId);
  if (!comment) throw new HttpError('not_found', 'Comment not found');
  const rootId = comment.parentId ?? comment.id;
  db.comments.setResolved(rootId, resolved ? actor : null);
  const cr = records.cr(comment.crId);
  records.event(
    resolved ? 'cr.thread_resolved' : 'cr.thread_reopened',
    actor,
    { workspace: cr.workspaceId, file: cr.fileId, cr: cr.id },
    { commentId: rootId },
  );
}

/** Close an open change request, or (with `reopen`) reopen a closed one whose draft is still active. */
/**
 * Why a change request cannot be reopened now, or null: the reopen route
 * refuses with it, and the page says it beside the button (`refusals.reopen`).
 */
export function reopenRefusal(core: WorkflowCore, crId: number): HttpError | null {
  const { records } = core;
  const cr = records.cr(crId);
  if (cr.status !== 'closed')
    return new HttpError('conflict', 'Only closed change requests can be reopened.');
  if (records.draft(cr.draftId).status !== 'active')
    return new HttpError('conflict', 'The draft is no longer active.', {
      reason: 'draft_not_active',
    });
  // one open request per draft (the database holds it too): two could both merge it
  if (records.openCrForDraft(cr.draftId))
    return new HttpError(
      'conflict',
      'Another change request is open on this draft. Close it before reopening this one.',
      { reason: 'already_exists' },
    );
  return null;
}

export function closeChangeRequest(
  core: WorkflowCore,
  crId: number,
  actor: string,
  reopen = false,
): void {
  const { db, records } = core;
  const cr = records.cr(crId);
  const scope = { workspace: cr.workspaceId, file: cr.fileId, cr: crId };
  if (reopen) {
    const refusal = reopenRefusal(core, crId);
    if (refusal) throw refusal;
    oneOpen(() => db.changeRequests.setStatus(crId, 'open'));
    records.event('cr.reopened', actor, scope);
    return;
  }
  if (cr.status !== 'open')
    throw new HttpError('conflict', 'This change request is not open.', {
      reason: 'request_not_open',
    });
  db.changeRequests.setStatus(crId, 'closed');
  records.event('cr.closed', actor, scope);
}

/**
 * A request opened or reopened while another was opened on the same draft:
 * the database's index refuses the second, in the words the check above uses.
 */
function oneOpen<T>(write: () => T): T {
  try {
    return write();
  } catch (error) {
    if (
      error instanceof Error &&
      /UNIQUE constraint failed: change_requests\.draft_id/.test(error.message)
    )
      throw new HttpError('conflict', 'This draft already has an open change request.', {
        reason: 'already_exists',
      });
    throw error;
  }
}
