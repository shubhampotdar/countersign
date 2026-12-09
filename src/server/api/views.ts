/**
 * The shapes the API sends for records that appear on several pages:
 * versions, change requests in lists, comment threads and activity events.
 */
import type { Anchor, FileKind } from '../../engine';
import type { ChangeRequestRow, CommentRow, EventRow, UserRow, VersionRow } from '../rows';
import type { Workflow } from '../workflow';

export interface VersionView {
  id: number;
  file_id: number;
  number: number;
  draft_id: number | null;
  message: string;
  author_id: string;
  created_at: string;
  change_request_id: number | null;
  source: string;
  tag: string | null;
  size: number;
  original_name: string | null;
  write_mode: string | null;
  locked: boolean;
  locked_by: string | null;
  locked_at: string | null;
  /** the blob hash, under the name a reader of the evidence pack would look for */
  sha256: string;
}

export function versionView(v: VersionRow): VersionView {
  return {
    id: v.id,
    file_id: v.file_id,
    number: v.number,
    draft_id: v.draft_id,
    message: v.message,
    author_id: v.author_id,
    created_at: v.created_at,
    change_request_id: v.change_request_id,
    source: v.source,
    tag: v.tag,
    size: v.size,
    original_name: v.original_name,
    write_mode: v.write_mode,
    locked: !!v.locked,
    locked_by: v.locked_by,
    locked_at: v.locked_at,
    sha256: v.blob,
  };
}

export type EventView = Omit<EventRow, 'data'> & { data: Record<string, unknown> };

export function eventView(e: EventRow): EventView {
  return { ...e, data: e.data ? JSON.parse(e.data) : {} };
}

/** Every user by id, for pages that show names and avatars. */
export function usersById(wf: Workflow): Record<string, UserRow> {
  const users = wf.db.all<UserRow>('SELECT * FROM users');
  return Object.fromEntries(users.map((u) => [u.id, u]));
}

/** A change request as listed on a workspace page. */
export interface CrSummary extends ChangeRequestRow {
  file: { id: number; name: string; kind: FileKind };
  draft_name: string;
  approvals: number;
  required: number;
  /** nothing blocks the merge (the impact rule is not checked in lists) */
  ready: boolean;
  comments: number;
  checks: { total: number; failed: number };
  reviewers: string[];
}

export function crSummary(wf: Workflow, cr: ChangeRequestRow): CrSummary {
  const { db } = wf;
  const { approvals, required, blockers } = wf.mergeBlockers(cr.id);
  const file = wf.file(cr.file_id);
  const draft = wf.draft(cr.draft_id);
  const checks = wf.latestChecks(cr.id, draft.head_version_id);
  const reviewers = db.all<{ user_id: string }>(
    'SELECT user_id FROM cr_reviewers WHERE cr_id = ?',
    cr.id,
  );
  return {
    ...cr,
    file: { id: file.id, name: file.name, kind: file.kind },
    draft_name: draft.name,
    approvals,
    required,
    ready: blockers.length === 0,
    comments: db.scalar('SELECT COUNT(*) AS n FROM comments WHERE cr_id = ?', cr.id),
    checks: { total: checks.length, failed: checks.filter((c) => c.status === 'failed').length },
    reviewers: reviewers.map((r) => r.user_id),
  };
}

export interface ThreadView extends Omit<CommentRow, 'anchor' | 'resolved'> {
  /** where the thread points in the head version */
  anchor: Anchor | null;
  /** where it pointed when written */
  originalAnchor: Anchor | null;
  /** what it pointed at no longer exists in the head version */
  outdated: boolean;
  resolved: boolean;
  replies: CommentRow[];
}

/**
 * The comment threads of a change request, each anchor followed to the head
 * version. A thread whose cell or paragraph was deleted since is marked
 * outdated and keeps its original anchor.
 */
export async function threads(
  wf: Workflow,
  crId: number,
  kind: FileKind,
  headVersionId: number,
): Promise<ThreadView[]> {
  const comments = wf.db.all<CommentRow>(
    'SELECT * FROM comments WHERE cr_id = ? ORDER BY id',
    crId,
  );
  const views: ThreadView[] = [];
  for (const comment of comments) {
    if (comment.parent_id) continue;
    const original: Anchor | null = comment.anchor ? JSON.parse(comment.anchor) : null;
    let mapped = original;
    let outdated = false;
    if (original && comment.version_id && comment.version_id !== headVersionId) {
      try {
        mapped = await wf.mapAnchorToVersion(kind, comment.version_id, headVersionId, original);
      } catch (e) {
        // one thread that cannot be followed should not take the whole page down
        console.error(`Could not follow comment ${comment.id} to version ${headVersionId}:`, e);
        mapped = null;
      }
      outdated = mapped === null;
    }
    views.push({
      ...comment,
      anchor: mapped ?? original,
      originalAnchor: original,
      outdated,
      resolved: !!comment.resolved,
      replies: comments.filter((reply) => reply.parent_id === comment.id),
    });
  }
  return views;
}
