/**
 * Records as the API shows them, for those that appear on several pages:
 * versions, activity events, comments and threads, change requests in lists.
 * The shapes are the contract's (src/shared/api/records.ts and its
 * neighbours); this is where stored rows become them.
 */
import type { Anchor, FileKind } from '../../engine';
import type { Page } from '../../shared/api/common';
import type { CommentRecord, CommentReply, CommentThread } from '../../shared/api/change-requests';
import type { ActivityEvent, UsersById, VersionView } from '../../shared/api/records';
import type { ChangeRequestSummary } from '../../shared/api/workspaces';
import type { ChangeRequestRow } from '../db/tables/change-requests';
import { shownEventData } from '../bounds';
import { RawJson } from './route';
import type { CommentRow } from '../db/tables/comments';
import type { EventRow } from '../db/tables/events';
import type { VersionRow } from '../db/tables/versions';
import type { Db } from '../db';
import { errorFields, type Logger } from '../log';
import type { Workflow } from '../workflow';
import { EMBEDDED_PAGE_SIZE, FIRST_ASCENDING, FIRST_DESCENDING, pageOf } from './pages';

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
    notices: JSON.parse(v.notices ?? '[]'),
    locked: v.locked,
    lockedBy: v.lockedBy,
    lockedAt: v.lockedAt,
    // the blob hash, under the name a reader of the evidence pack would look for
    sha256: v.blob,
  };
}

export function eventView(e: EventRow): ActivityEvent {
  // bounded: an event is never larger than an answer carries
  return { ...e, data: shownEventData(e.data) };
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
    mentions: JSON.parse(c.mentions) as string[],
  };
}

/** Every short string in a page, outside the files' own contents, which are not walked. */
function stringsIn(value: unknown, into: Set<string>, depth = 0): void {
  if (typeof value === 'string') {
    if (value.length <= MAX_USER_ID) into.add(value);
  } else if (
    value !== null &&
    typeof value === 'object' &&
    !(value instanceof RawJson) &&
    depth < 16
  )
    for (const v of Array.isArray(value) ? value : Object.values(value))
      stringsIn(v, into, depth + 1);
}
const MAX_USER_ID = 64;

/**
 * A page with the people it names, by id, for names and avatars: those of its
 * strings that are the id of someone who is, or once acted, in its workspace.
 * Nobody else on the instance is named.
 */
export function withUsers<T extends object>(
  wf: { db: Db },
  workspaceId: number,
  page: T,
): T & { users: UsersById } {
  const strings = new Set<string>();
  stringsIn(page, strings);
  const users = wf.db.users.ofWorkspaceAmong(workspaceId, [...strings]);
  return { ...page, users: Object.fromEntries(users.map((u) => [u.id, u])) };
}

/**
 * A page whose items are in different workspaces, with the people they name:
 * each item's people as its own workspace would name them.
 */
export function withUsersAcross<T extends { workspaceId: number }>(
  wf: { db: Db },
  page: Page<T>,
): Page<T> & { users: UsersById } {
  const users: UsersById = {};
  for (const workspaceId of new Set(page.items.map((item) => item.workspaceId)))
    Object.assign(
      users,
      withUsers(wf, workspaceId, { items: page.items.filter((i) => i.workspaceId === workspaceId) })
        .users,
    );
  return { ...page, users };
}

/** A change request as listed on a workspace page. */
export async function crSummary(wf: Workflow, cr: ChangeRequestRow): Promise<ChangeRequestSummary> {
  const { db } = wf;
  const { approvals, required, blockers } = wf.mergeBlockers(cr.id);
  const file = wf.file(cr.fileId);
  const draft = wf.draft(cr.draftId);
  // what counts: a report that does not is listed on the change request's page
  const checks = wf.latestChecks(cr.id, draft.headVersionId).filter((c) => c.counts);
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
    // what kinds of change it contains: stored after the first diff; a list never waits for one
    diff: await wf.diffSummary(draft.baseVersionId, draft.headVersionId, { wait: false }),
  };
}

/** A page of a draft's versions, newest first. */
export function draftVersionsOf(
  wf: Workflow,
  draftId: number,
  below: number,
  limit: number,
): Page<VersionView> {
  const page = pageOf(wf.db.versions.draftPage(draftId, below, limit + 1), limit, (v) => v.number);
  return { items: page.rows.map(versionView), nextCursor: page.nextCursor };
}

function replyView(reply: CommentRow): CommentReply {
  return { id: reply.id, authorId: reply.authorId, body: reply.body, createdAt: reply.createdAt };
}

/** A page of a thread's replies, oldest first. */
export function repliesOf(
  wf: Workflow,
  threadId: number,
  after: number,
  limit: number,
): Page<CommentReply> {
  const page = pageOf(wf.db.comments.replyPage(threadId, after, limit + 1), limit, (r) => r.id);
  return { items: page.rows.map(replyView), nextCursor: page.nextCursor };
}

/**
 * A page of the comment threads of a change request, newest first, each anchor
 * followed to the head version and each with its first page of replies. A
 * thread whose cell or paragraph was deleted since is marked outdated and
 * keeps its original anchor.
 */
export async function threads(
  wf: Workflow,
  log: Logger,
  crId: number,
  kind: FileKind,
  headVersionId: number,
  below = FIRST_DESCENDING,
  limit = EMBEDDED_PAGE_SIZE,
): Promise<Page<CommentThread>> {
  const page = pageOf(wf.db.comments.threadPage(crId, below, limit + 1), limit, (c) => c.id);
  const views: CommentThread[] = [];
  for (const comment of page.rows) {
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
      ...(({ items, nextCursor }) => ({ replies: items, repliesNextCursor: nextCursor }))(
        repliesOf(wf, comment.id, FIRST_ASCENDING, EMBEDDED_PAGE_SIZE),
      ),
    });
  }
  return { items: views, nextCursor: page.nextCursor };
}
