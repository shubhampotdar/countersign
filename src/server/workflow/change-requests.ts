/**
 * Change requests (pull requests): opening one on a draft, reviewers,
 * reviews, comment threads, closing and reopening. Merging is in merge.ts.
 */
import type { Anchor } from '../../engine';
import { HttpError } from '../errors';
import type { ChangeRequestRow } from '../db/tables/change-requests';
import type { CommentRow } from '../db/tables/comments';
import type { ReviewState } from '../db/tables/reviews';
import { runChecks } from './checks';
import type { WorkflowCore } from './core';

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
  if (draft.status !== 'active') throw new HttpError('conflict', 'This draft is no longer active.');
  if (draft.head_version_id === draft.base_version_id)
    throw new HttpError(
      'invalid_request',
      'Add at least one version to the draft before asking for review.',
    );
  if (records.openCrForDraft(draftId))
    throw new HttpError('conflict', 'This draft already has an open change request.');
  if (!title.trim()) throw new HttpError('invalid_request', 'Give the change request a title.');
  const file = records.file(draft.file_id);
  const number = db.changeRequests.nextNumber(file.workspace_id);
  const invited = [...new Set(reviewers)].filter((r) => r !== actor);
  const crId = db.tx(() => {
    const id = db.changeRequests.insert({
      number,
      workspaceId: file.workspace_id,
      fileId: file.id,
      draftId,
      title: title.trim(),
      description: description.trim(),
      authorId: actor,
    });
    for (const reviewer of invited) {
      records.user(reviewer);
      db.reviewers.add(id, reviewer);
    }
    records.event(
      'cr.opened',
      actor,
      { workspace: file.workspace_id, file: file.id, cr: id },
      { title: title.trim(), reviewers: invited },
    );
    return id;
  });
  await runChecks(core, crId);
  return records.cr(crId);
}

/** Replace the requested reviewers. The author cannot review their own request. */
export function setReviewers(
  core: WorkflowCore,
  crId: number,
  reviewers: string[],
  actor: string,
): void {
  const { db, records } = core;
  const cr = records.cr(crId);
  for (const reviewer of reviewers) records.user(reviewer);
  db.reviewers.clear(crId);
  for (const reviewer of new Set(reviewers))
    if (reviewer !== cr.author_id) db.reviewers.add(crId, reviewer);
  records.event(
    'cr.reviewers',
    actor,
    { workspace: cr.workspace_id, file: cr.file_id, cr: crId },
    { reviewers },
  );
}

/** Approve or request changes. The review is bound to the exact bytes of the head version. */
export function review(
  core: WorkflowCore,
  crId: number,
  state: ReviewState,
  body: string,
  actor: string,
): void {
  const { db, records } = core;
  const cr = records.cr(crId);
  if (cr.status !== 'open') throw new HttpError('conflict', 'This change request is not open.');
  if (cr.author_id === actor)
    throw new HttpError(
      'forbidden',
      'You cannot approve or request changes on your own change request.',
    );
  if (state === 'changes_requested' && !body.trim())
    throw new HttpError('invalid_request', 'Say what needs to change.');
  const draft = records.draft(cr.draft_id);
  const reviewed = records.version(draft.head_version_id);
  db.reviews.insert({
    crId,
    userId: actor,
    state,
    body: body.trim(),
    versionId: reviewed.id,
    versionSha: reviewed.blob,
  });
  db.reviewers.add(crId, actor);
  db.changeRequests.touch(crId);
  records.event(
    state === 'approved' ? 'cr.approved' : 'cr.changes_requested',
    actor,
    { workspace: cr.workspace_id, file: cr.file_id, cr: crId },
    { body: body.trim(), versionId: draft.head_version_id },
  );
}

/**
 * Start a thread (optionally anchored to a cell or paragraph of the head
 * version) or reply to one. Replying to a resolved thread reopens it.
 */
export function addComment(
  core: WorkflowCore,
  crId: number,
  body: string,
  anchor: Anchor | null,
  parentId: number | null,
  actor: string,
): CommentRow {
  const { db, records } = core;
  const cr = records.cr(crId);
  if (!body.trim()) throw new HttpError('invalid_request', 'Comment is empty.');
  const draft = records.draft(cr.draft_id);
  let threadAnchor = anchor;
  if (parentId) {
    const parent = db.comments.get(parentId);
    if (parent?.cr_id !== crId) throw new HttpError('not_found', 'Thread not found');
    // replies take the thread's anchor
    threadAnchor = null;
    if (parent.resolved) db.comments.setResolved(parentId, null);
  }
  const id = db.comments.insert({
    crId,
    parentId,
    authorId: actor,
    body: body.trim(),
    anchor: threadAnchor ? JSON.stringify(threadAnchor) : null,
    versionId: draft.head_version_id,
  });
  db.changeRequests.touch(crId);
  records.event(
    parentId ? 'cr.reply' : 'cr.comment',
    actor,
    { workspace: cr.workspace_id, file: cr.file_id, cr: crId },
    {
      commentId: id,
      parentId,
      excerpt: body.trim().slice(0, COMMENT_EXCERPT_LENGTH),
      anchor: threadAnchor,
    },
  );
  const comment = db.comments.get(id);
  if (!comment) throw new Error(`Comment ${id} was not stored`);
  return comment;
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
  const rootId = comment.parent_id ?? comment.id;
  db.comments.setResolved(rootId, resolved ? actor : null);
  const cr = records.cr(comment.cr_id);
  records.event(
    resolved ? 'cr.thread_resolved' : 'cr.thread_reopened',
    actor,
    { workspace: cr.workspace_id, file: cr.file_id, cr: cr.id },
    { commentId: rootId },
  );
}

/** Close an open change request, or (with `reopen`) reopen a closed one whose draft is still active. */
export function closeChangeRequest(
  core: WorkflowCore,
  crId: number,
  actor: string,
  reopen = false,
): void {
  const { db, records } = core;
  const cr = records.cr(crId);
  const scope = { workspace: cr.workspace_id, file: cr.file_id, cr: crId };
  if (reopen) {
    if (cr.status !== 'closed')
      throw new HttpError('conflict', 'Only closed change requests can be reopened.');
    if (records.draft(cr.draft_id).status !== 'active')
      throw new HttpError('conflict', 'The draft is no longer active.');
    db.changeRequests.setStatus(crId, 'open');
    records.event('cr.reopened', actor, scope);
    return;
  }
  if (cr.status !== 'open') throw new HttpError('conflict', 'This change request is not open.');
  db.changeRequests.setStatus(crId, 'closed');
  records.event('cr.closed', actor, scope);
}
