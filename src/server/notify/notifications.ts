/**
 * Notifications (D18). Each workflow event that concerns people becomes one
 * notification per person, written in the event's own transaction, and an
 * email when the instance can send one and the person wants that kind. Only
 * members of the workspace are notified, never the person who acted.
 */
import { changeRequestLink } from '../../shared/api/links';
import type { NotificationType } from '../../shared/api/notifications';
import type { Db } from '../db';
import type { ChangeRequestRow } from '../db/tables/change-requests';
import { errorFields, type Logger } from '../log';
import { queueEmail } from '../mail/outbox';
import type { WorkflowEvent } from '../workflow/records';

export interface Notice {
  userId: string;
  type: NotificationType;
  text: string;
  commentId: number | null;
}

/** Every kind is emailed until a person turns it off. */
export function emailWanted(db: Db, userId: string, type: NotificationType): boolean {
  return db.notifications.preferences(userId).get(type) ?? true;
}

const checks = (n: number): string => (n === 1 ? '1 check' : `${n} checks`);

/** "1 check failed and 2 did not run" */
function checkOutcome(failed: number, notRun: number): string {
  if (!notRun) return `${checks(failed)} failed`;
  if (!failed) return `${checks(notRun)} did not run`;
  return `${checks(failed)} failed and ${notRun} did not run`;
}

/**
 * Why approvals were dismissed, as the event says it (drafts.ts, comparisons.ts), and by whom
 * when someone did it: a row key changed. A new version (and an event saying no reason) is told
 * as it always was.
 */
function whyDismissed(reason: unknown, by: string | null): string {
  const said = typeof reason === 'string' ? reason.trim().replace(/\.$/, '') : '';
  if (!said || /^A new version was added/i.test(said)) return 'a new version was added after it';
  const why = said[0].toLowerCase() + said.slice(1);
  return by ? `${why}, by ${by}` : why;
}

function title(cr: ChangeRequestRow): string {
  return `#${cr.number} “${cr.title}”`;
}

/** Who hears about `event`, and in what words. */
export function noticesFor(db: Db, event: WorkflowEvent): Notice[] {
  const crId = event.scope.cr;
  const cr = crId === undefined || crId === null ? undefined : db.changeRequests.get(crId);
  if (!cr) return [];
  const actorName = event.actor ? (db.users.get(event.actor)?.name ?? 'Someone') : 'Countersign';
  const commentId = typeof event.data.commentId === 'number' ? event.data.commentId : null;
  const people = (
    ids: Iterable<string>,
    type: NotificationType,
    text: string,
    comment = commentId,
  ): Notice[] => [...new Set(ids)].map((userId) => ({ userId, type, text, commentId: comment }));
  const involved = (): string[] => [cr.authorId, ...db.reviewers.of(cr.id)];
  const t = title(cr);
  switch (event.type) {
    case 'cr.opened':
    case 'cr.reviewers':
      // a change of reviewers tells only those newly asked
      return people(
        (event.type === 'cr.reviewers' ? event.data.users : event.data.reviewers) ?? [],
        'review_requested',
        `${actorName} asked you to review ${t}.`,
      );
    case 'cr.approved':
      return people([cr.authorId], 'review_submitted', `${actorName} approved ${t}.`);
    case 'cr.changes_requested':
      return people([cr.authorId], 'review_submitted', `${actorName} requested changes on ${t}.`);
    case 'cr.comment': {
      const mentioned = event.data.users ?? [];
      return [
        ...people(mentioned, 'mention', `${actorName} mentioned you on ${t}.`),
        ...people(
          [cr.authorId].filter((id) => !mentioned.includes(id)),
          'comment',
          `${actorName} commented on ${t}.`,
        ),
      ];
    }
    case 'cr.reply': {
      const mentioned = event.data.users ?? [];
      const threadId = typeof event.data.parentId === 'number' ? event.data.parentId : null;
      const writers = threadId ? db.comments.writersOf(threadId) : [];
      return [
        ...people(mentioned, 'mention', `${actorName} mentioned you on ${t}.`),
        ...people(
          [cr.authorId, ...writers].filter((id) => !mentioned.includes(id)),
          'reply',
          `${actorName} replied in a thread on ${t}.`,
        ),
      ];
    }
    case 'cr.approvals_dismissed':
      return people(
        event.data.users ?? [],
        'approvals_dismissed',
        `Your approval of ${t} was dismissed: ${whyDismissed(event.data.reason, event.actor ? actorName : null)}.`,
      );
    case 'cr.merged':
      return people(involved(), 'merged', `${actorName} merged ${t}.`);
    case 'cr.closed':
      return people(involved(), 'closed', `${actorName} closed ${t}.`);
    case 'cr.checks': {
      // a check that did not run has not passed, and is said so
      const failed = typeof event.data.failed === 'number' ? event.data.failed : 0;
      const notRun = typeof event.data.notRun === 'number' ? event.data.notRun : 0;
      if (!failed && !notRun) return [];
      return people([cr.authorId], 'checks', `On ${t}, ${checkOutcome(failed, notRun)}.`, null);
    }
    case 'cr.check_reported': {
      const status = event.data.status;
      if (status !== 'failed' && status !== 'not-run') return [];
      const name = typeof event.data.name === 'string' ? event.data.name : 'a check';
      const outcome = status === 'failed' ? 'failed' : 'did not run';
      return people([cr.authorId], 'checks', `On ${t}, the check “${name}” ${outcome}.`, null);
    }
    default:
      return [];
  }
}

export interface NotifySettings {
  /** the instance sends email */
  email: boolean;
  /** where links in email point */
  origin: string;
}

/**
 * At most this many emails reach one address in an hour, the last saying that
 * more are waiting: a flood of comments or mentions stays in the app.
 */
export const MAX_NOTIFICATION_EMAILS_PER_HOUR = 20;
const HOUR_MS = 60 * 60 * 1000;

/** Turn every event `listen` hears into notifications, and email where wanted. */
export function startNotifying(
  db: Db,
  listen: (listener: (event: WorkflowEvent) => void) => () => void,
  settings: NotifySettings,
  log: Logger,
): () => void {
  return listen((event) => {
    try {
      notify(db, event, settings);
    } catch (error) {
      // a notification that cannot be written must not undo what happened
      log.error('Could not write notifications', { event: event.type, ...errorFields(error) });
    }
  });
}

export function notify(db: Db, event: WorkflowEvent, settings: NotifySettings): void {
  const workspaceId = event.scope.workspace;
  if (workspaceId === undefined || workspaceId === null) return;
  const sent = new Set<string>();
  for (const notice of noticesFor(db, event)) {
    // one notice per person per event, and none to the person who acted or anyone outside
    if (notice.userId === event.actor || sent.has(notice.userId)) continue;
    if (!db.members.get(workspaceId, notice.userId)) continue;
    sent.add(notice.userId);
    db.notifications.insert({
      userId: notice.userId,
      type: notice.type,
      workspaceId,
      crId: event.scope.cr ?? null,
      commentId: notice.commentId,
      actorId: event.actor,
      text: notice.text,
    });
    if (!settings.email || !emailWanted(db, notice.userId, notice.type)) continue;
    const to = db.users.emailOf(notice.userId);
    if (!to) continue;
    const lately = db.emailOutbox.countTo(to, new Date(Date.now() - HOUR_MS).toISOString());
    if (lately >= MAX_NOTIFICATION_EMAILS_PER_HOUR) continue;
    if (lately === MAX_NOTIFICATION_EMAILS_PER_HOUR - 1) {
      queueEmail(db, {
        to,
        subject: 'More notifications are waiting for you',
        text: `You have had ${MAX_NOTIFICATION_EMAILS_PER_HOUR} emails in the last hour, so the rest are waiting in the app. Email starts again within the hour.\n\n${settings.origin}`,
      });
      continue;
    }
    const workspace = db.workspaces.get(workspaceId);
    queueEmail(db, {
      to,
      subject: `${notice.text.replace(/\.$/, '')}${workspace ? ` (${workspace.name})` : ''}`,
      text: `${notice.text}\n\n${event.scope.cr ? changeRequestLink(settings.origin, event.scope.cr) : settings.origin}\n\nChoose which notifications reach you by email in your account settings.`,
    });
  }
}
