/**
 * Whether an approval counts, worked out from facts at the moment of asking,
 * never from a flag set when a version happened to arrive: so no sequence of
 * closing, reopening or adding versions while closed can make one count for
 * bytes nobody approved. The merge preview, the merge and every count of
 * approvals use this one function.
 *
 * An approval names a version. It counts for the draft's newest version if it
 * names that version, or if the workspace keeps approvals across the author's
 * own later versions and every version since was added by the change
 * request's author. Nobody's approval counts for content they wrote: the one
 * who opened the request and everyone who added a version to its draft.
 */
import type { ChangeRequestRow } from '../db/tables/change-requests';
import type { ReviewRow } from '../db/tables/reviews';
import type { WorkflowCore } from './core';

export interface Approval {
  /** the person's latest review */
  review: ReviewRow;
  /** whether it counts toward the approvals the merge needs */
  counts: boolean;
  /** why it does not count, in a sentence; null when it counts or is not an approval */
  reason: string | null;
}

/** The people who wrote part of a change request: its opener and every version's author. */
export function writersOf(core: WorkflowCore, cr: ChangeRequestRow): Set<string> {
  const versions = core.db.versions.ofDraft(cr.draftId, 'oldest first');
  return new Set([cr.authorId, ...versions.map((v) => v.authorId)]);
}

/** Each reviewer's latest review, and whether it counts now. */
export function approvalsOf(core: WorkflowCore, crId: number): Map<string, Approval> {
  const { db, records } = core;
  const cr = records.cr(crId);
  const draft = records.draft(cr.draftId);
  const workspace = records.workspace(cr.workspaceId);
  const versions = db.versions.ofDraft(draft.id, 'oldest first');
  const writers = writersOf(core, cr);
  // where each version sits: the starting point (from Main) comes before them all
  const position = new Map<number, number>([[draft.baseVersionId, -1]]);
  for (const [i, v] of versions.entries()) position.set(v.id, i);
  const headAt = position.get(draft.headVersionId) ?? -1;

  const verdict = (review: ReviewRow): string | null => {
    if (writers.has(review.userId))
      return `${records.user(review.userId).name} ${review.userId === cr.authorId ? 'opened this change request' : 'added a version to this draft'}, so their approval does not count.`;
    // a dismissal stands, though the facts below say why when they can
    const dismissed = review.dismissed ? (review.dismissedReason ?? 'It was dismissed.') : null;
    if (review.versionId === draft.headVersionId) return dismissed;
    const at = position.get(review.versionId);
    if (at === undefined || at > headAt)
      return 'It was given to a version this draft no longer leads to.';
    const later = versions.slice(at + 1, headAt + 1);
    const given =
      review.versionId === draft.baseVersionId
        ? 'the starting point'
        : `version ${versions[at].number}`;
    if (workspace.dismissStaleApprovals)
      return `It was given to ${given}; the draft has changed since.`;
    const other = later.find((v) => v.authorId !== cr.authorId);
    return other
      ? `Version ${other.number}, added by ${records.user(other.authorId).name} after it was given, has not been approved.`
      : dismissed;
  };

  const latest = new Map<string, Approval>();
  for (const review of db.reviews.ofChangeRequest(crId)) {
    const reason = review.state === 'approved' ? verdict(review) : null;
    latest.set(review.userId, {
      review,
      counts: review.state === 'approved' && reason === null,
      reason,
    });
  }
  return latest;
}

/** How many approvals count now. */
export function countedApprovals(core: WorkflowCore, crId: number): number {
  return [...approvalsOf(core, crId).values()].filter((a) => a.counts).length;
}

/** Whether `userId`'s approval counts now. */
export function approvedBy(core: WorkflowCore, crId: number, userId: string): boolean {
  return approvalsOf(core, crId).get(userId)?.counts ?? false;
}
