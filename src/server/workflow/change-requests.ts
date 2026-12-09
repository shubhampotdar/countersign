/**
 * Change requests (pull requests): opening one on a draft, reviewers,
 * reviews, comment threads, closing and reopening. Merging is in merge.ts.
 */
import type { Anchor } from '../../engine';
import { HttpError } from '../errors';
import type { ChangeRequestRow, CommentRow, ReviewState } from '../rows';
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
  if (draft.status !== 'active') throw new HttpError(409, 'This draft is no longer active.');
  if (draft.head_version_id === draft.base_version_id)
    throw new HttpError(400, 'Add at least one version to the draft before asking for review.');
  if (records.openCrForDraft(draftId))
    throw new HttpError(409, 'This draft already has an open change request.');
  if (!title.trim()) throw new HttpError(400, 'Give the change request a title.');
  const file = records.file(draft.file_id);
  const number = db.scalar(
    'SELECT COALESCE(MAX(number),0)+1 AS n FROM change_requests WHERE workspace_id = ?',
    file.workspace_id,
  );
  const invited = [...new Set(reviewers)].filter((r) => r !== actor);
  const crId = db.tx(() => {
    const { id } = db.run(
      `INSERT INTO change_requests (number, workspace_id, file_id, draft_id, title, description, author_id, created_at, updated_at)
       VALUES (?,?,?,?,?,?,?,?,?)`,
      number,
      file.workspace_id,
      file.id,
      draftId,
      title.trim(),
      description.trim(),
      actor,
      db.now(),
      db.now(),
    );
    for (const reviewer of invited) {
      records.user(reviewer);
      db.run('INSERT INTO cr_reviewers (cr_id, user_id) VALUES (?,?)', id, reviewer);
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
  db.run('DELETE FROM cr_reviewers WHERE cr_id = ?', crId);
  for (const reviewer of new Set(reviewers))
    if (reviewer !== cr.author_id)
      db.run('INSERT INTO cr_reviewers (cr_id, user_id) VALUES (?,?)', crId, reviewer);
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
  if (cr.status !== 'open') throw new HttpError(409, 'This change request is not open.');
  if (cr.author_id === actor)
    throw new HttpError(403, 'You cannot approve or request changes on your own change request.');
  if (state === 'changes_requested' && !body.trim())
    throw new HttpError(400, 'Say what needs to change.');
  const draft = records.draft(cr.draft_id);
  const reviewed = records.version(draft.head_version_id);
  db.run(
    'INSERT INTO reviews (cr_id, user_id, state, body, version_id, version_sha, created_at) VALUES (?,?,?,?,?,?,?)',
    crId,
    actor,
    state,
    body.trim(),
    reviewed.id,
    reviewed.blob,
    db.now(),
  );
  if (!db.get('SELECT 1 FROM cr_reviewers WHERE cr_id = ? AND user_id = ?', crId, actor))
    db.run('INSERT INTO cr_reviewers (cr_id, user_id) VALUES (?,?)', crId, actor);
  db.run('UPDATE change_requests SET updated_at = ? WHERE id = ?', db.now(), crId);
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
  if (!body.trim()) throw new HttpError(400, 'Comment is empty.');
  const draft = records.draft(cr.draft_id);
  let threadAnchor = anchor;
  if (parentId) {
    const parent = db.get<CommentRow>(
      'SELECT * FROM comments WHERE id = ? AND cr_id = ?',
      parentId,
      crId,
    );
    if (!parent) throw new HttpError(404, 'Thread not found');
    // replies take the thread's anchor
    threadAnchor = null;
    if (parent.resolved)
      db.run(
        'UPDATE comments SET resolved = 0, resolved_by = NULL, resolved_at = NULL WHERE id = ?',
        parentId,
      );
  }
  const { id } = db.run(
    'INSERT INTO comments (cr_id, parent_id, author_id, body, anchor, version_id, created_at) VALUES (?,?,?,?,?,?,?)',
    crId,
    parentId,
    actor,
    body.trim(),
    threadAnchor ? JSON.stringify(threadAnchor) : null,
    draft.head_version_id,
    db.now(),
  );
  db.run('UPDATE change_requests SET updated_at = ? WHERE id = ?', db.now(), crId);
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
  const comment = db.get<CommentRow>('SELECT * FROM comments WHERE id = ?', id);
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
  const comment = db.get<CommentRow>('SELECT * FROM comments WHERE id = ?', commentId);
  if (!comment) throw new HttpError(404, 'Comment not found');
  const rootId = comment.parent_id ?? comment.id;
  db.run(
    'UPDATE comments SET resolved = ?, resolved_by = ?, resolved_at = ? WHERE id = ?',
    resolved ? 1 : 0,
    resolved ? actor : null,
    resolved ? db.now() : null,
    rootId,
  );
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
      throw new HttpError(409, 'Only closed change requests can be reopened.');
    if (records.draft(cr.draft_id).status !== 'active')
      throw new HttpError(409, 'The draft is no longer active.');
    db.run(
      "UPDATE change_requests SET status = 'open', updated_at = ? WHERE id = ?",
      db.now(),
      crId,
    );
    records.event('cr.reopened', actor, scope);
    return;
  }
  if (cr.status !== 'open') throw new HttpError(409, 'This change request is not open.');
  db.run(
    "UPDATE change_requests SET status = 'closed', updated_at = ? WHERE id = ?",
    db.now(),
    crId,
  );
  records.event('cr.closed', actor, scope);
}
