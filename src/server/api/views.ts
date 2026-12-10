/**
 * Records as the API shows them, for those that appear on several pages:
 * versions, activity events, comments and threads, change requests in lists.
 * The shapes are the contract's (src/shared/api/records.ts and its
 * neighbours); this is where stored rows become them.
 */
import type { Anchor, FileKind } from '../../engine';
import type { CommentRecord, CommentThread } from '../../shared/api/change-requests';
import type { ActivityEvent, UsersById, VersionView } from '../../shared/api/records';
import type { ChangeRequestSummary } from '../../shared/api/workspaces';
import type { ChangeRequestRow } from '../db/tables/change-requests';
import type { CommentRow } from '../db/tables/comments';
import type { EventRow } from '../db/tables/events';
import type { VersionRow } from '../db/tables/versions';
import { errorFields, type Logger } from '../log';
import type { Workflow } from '../workflow';

export function versionView(v: VersionRow): VersionView {
  return {
    id: v.id,
    fileId: v.fileId,
    number: v.number,
    draftId: v.draftId,
    message: v.message,
    authorId: v.authorId,
    createdAt: v.createdAt,
    changeRequestId: v.changeRequestId,
    source: v.source,
    tag: v.tag,
    size: v.size,
    originalName: v.originalName,
    writeMode: v.writeMode,
    locked: v.locked,
    lockedBy: v.lockedBy,
    lockedAt: v.lockedAt,
    // the blob hash, under the name a reader of the evidence pack would look for
    sha256: v.blob,
  };
}

export function eventView(e: EventRow): ActivityEvent {
  return { ...e, data: e.data ? JSON.parse(e.data) : {} };
}

function anchorOf(comment: CommentRow): Anchor | null {
  return comment.anchor ? JSON.parse(comment.anchor) : null;
}

export function commentView(c: CommentRow): CommentRecord {
  return {
    id: c.id,
    crId: c.crId,
    parentId: c.parentId,
    authorId: c.authorId,
    body: c.body,
    anchor: anchorOf(c),
    versionId: c.versionId,
    createdAt: c.createdAt,
  };
}

/** Every user by id, for pages that show names and avatars. */
export function usersById(wf: Workflow): UsersById {
  return Object.fromEntries(wf.db.users.all().map((u) => [u.id, u]));
}

/** A change request as listed on a workspace page. */
export async function crSummary(wf: Workflow, cr: ChangeRequestRow): Promise<ChangeRequestSummary> {
  const { db } = wf;
  const { approvals, required, blockers } = wf.mergeBlockers(cr.id);
  const file = wf.file(cr.fileId);
  const draft = wf.draft(cr.draftId);
  const checks = wf.latestChecks(cr.id, draft.headVersionId);
  return {
    ...cr,
    file: { id: file.id, name: file.name, kind: file.kind },
    draftName: draft.name,
    approvals,
    required,
    // the impact rule is not checked in lists: it needs the merge computed
    ready: blockers.length === 0,
    comments: db.comments.count(cr.id),
    checks: {
      total: checks.length,
      failed: checks.filter((c) => c.status === 'failed').length,
      notRun: checks.filter((c) => c.status === 'not-run').length,
    },
    reviewers: db.reviewers.of(cr.id),
    // what kinds of change it contains (stored after the first diff, so this rarely parses a file)
    diff: await wf.diffSummary(draft.baseVersionId, draft.headVersionId),
  };
}

/**
 * The comment threads of a change request, each anchor followed to the head
 * version. A thread whose cell or paragraph was deleted since is marked
 * outdated and keeps its original anchor.
 */
export async function threads(
  wf: Workflow,
  log: Logger,
  crId: number,
  kind: FileKind,
  headVersionId: number,
): Promise<CommentThread[]> {
  const comments = wf.db.comments.ofChangeRequest(crId);
  const views: CommentThread[] = [];
  for (const comment of comments) {
    if (comment.parentId) continue;
    const original = anchorOf(comment);
    let mapped = original;
    let outdated = false;
    if (original && comment.versionId && comment.versionId !== headVersionId) {
      try {
        mapped = await wf.mapAnchorToVersion(kind, comment.versionId, headVersionId, original);
      } catch (e) {
        // one thread that cannot be followed should not take the whole page down
        log.error('Could not follow a comment to the latest version', {
          commentId: comment.id,
          versionId: headVersionId,
          ...errorFields(e),
        });
        mapped = null;
      }
      outdated = mapped === null;
    }
    views.push({
      id: comment.id,
      crId: comment.crId,
      authorId: comment.authorId,
      body: comment.body,
      createdAt: comment.createdAt,
      anchor: mapped ?? original,
      originalAnchor: original,
      outdated,
      resolved: comment.resolved,
      resolvedBy: comment.resolvedBy,
      replies: comments
        .filter((reply) => reply.parentId === comment.id)
        .map((reply) => ({
          id: reply.id,
          authorId: reply.authorId,
          body: reply.body,
          createdAt: reply.createdAt,
        })),
    });
  }
  return views;
}
