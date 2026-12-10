/**
 * Turns workflow events into queued webhook deliveries (D19), in the event's
 * own transaction: a delivery exists exactly when what it reports happened.
 */
import { changeRequestLink } from '../../shared/api/links';
import { audit } from '../auth/audit';
import {
  type DeliveredEvent,
  MAX_PENDING_DELIVERIES,
  type WebhookEvent,
  type WebhookPayload,
} from '../../shared/api/webhooks';
import type { Db } from '../db';
import { timestamp } from '../db/time';
import { errorFields, type Logger } from '../log';
import type { WorkflowEvent } from '../workflow/records';

type Data = WebhookPayload['data'];

/** The webhook event a workflow event is, and what its payload says beyond the basics. */
function translate(db: Db, event: WorkflowEvent): { name: WebhookEvent; data: Data } | null {
  const d = event.data;
  const versionId = typeof d.versionId === 'number' ? d.versionId : undefined;
  switch (event.type) {
    case 'cr.opened':
      return { name: 'change_request.opened', data: {} };
    case 'cr.version_added': {
      const v = versionId === undefined ? undefined : db.versions.get(versionId);
      return {
        name: 'change_request.updated',
        data: v ? { version: { id: v.id, number: v.number } } : {},
      };
    }
    case 'cr.closed':
      return { name: 'change_request.closed', data: {} };
    case 'cr.reopened':
      return { name: 'change_request.reopened', data: {} };
    case 'cr.merged': {
      const id = typeof d.versionId === 'number' ? d.versionId : null;
      return {
        name: 'change_request.merged',
        data: id && typeof d.number === 'number' ? { version: { id, number: d.number } } : {},
      };
    }
    case 'cr.approved':
    case 'cr.changes_requested':
      return {
        name: 'review.submitted',
        data: {
          review: { state: event.type === 'cr.approved' ? 'approved' : 'changes_requested' },
        },
      };
    case 'cr.comment':
    case 'cr.reply':
      return typeof d.commentId === 'number'
        ? {
            name: 'comment.created',
            data: {
              comment: {
                id: d.commentId,
                parentId: typeof d.parentId === 'number' ? d.parentId : null,
              },
            },
          }
        : null;
    case 'cr.checks':
      return versionId === undefined
        ? null
        : {
            name: 'check.completed',
            data: {
              check: {
                name: 'Built-in checks',
                status: (d.failed ?? 0) > 0 ? 'failed' : (d.notRun ?? 0) > 0 ? 'not-run' : 'passed',
                versionId,
              },
            },
          };
    case 'cr.check_reported':
      return versionId === undefined || !d.name
        ? null
        : {
            name: 'check.completed',
            data: { check: { name: d.name, status: d.status ?? '', versionId } },
          };
    case 'file.added':
      return { name: 'file.created', data: {} };
    default:
      return null;
  }
}

/** The payload of one delivery. */
export function payloadOf(
  db: Db,
  delivery: { id: number; event: DeliveredEvent },
  scope: { workspaceId: number; fileId?: number | null; crId?: number | null },
  actor: string | null,
  data: Data,
  origin: string | null,
): WebhookPayload {
  const workspace = db.workspaces.get(scope.workspaceId);
  const file = scope.fileId ? db.files.get(scope.fileId) : undefined;
  const cr = scope.crId ? db.changeRequests.get(scope.crId) : undefined;
  const person = actor ? db.users.get(actor) : undefined;
  return {
    event: delivery.event,
    deliveryId: delivery.id,
    at: timestamp(),
    workspace: { id: scope.workspaceId, name: workspace?.name ?? '' },
    actor: person ? { id: person.id, name: person.name } : null,
    data: {
      ...(file && { file: { id: file.id, name: file.name } }),
      ...(cr && {
        changeRequest: { id: cr.id, number: cr.number, title: cr.title, status: cr.status },
      }),
      ...data,
      ...(cr && origin && { url: changeRequestLink(origin, cr.id) }),
    },
  };
}

/**
 * Queue one delivery of `name` to each active webhook of the workspace that
 * asked for it. A webhook with as many waiting as it may has the oldest of
 * them marked failed to make room: an event is never refused.
 */
export function dispatch(db: Db, event: WorkflowEvent, origin: string | null): number {
  const workspaceId = event.scope.workspace;
  if (workspaceId === undefined || workspaceId === null) return 0;
  const translated = translate(db, event);
  if (!translated) return 0;
  let queued = 0;
  for (const hook of db.webhooks.ofWorkspace(workspaceId)) {
    const events = JSON.parse(hook.events) as string[];
    if (!hook.active || !events.includes(translated.name)) continue;
    const dropped = db.deliveries.dropPending(
      hook.id,
      MAX_PENDING_DELIVERIES - 1,
      `Not sent: more than ${MAX_PENDING_DELIVERIES} deliveries were waiting for this webhook.`,
    );
    // counted on the webhook for its settings; audited once for each run of drops
    if (dropped && db.webhooks.dropped(hook.id, dropped, timestamp()))
      audit(db, null, null, {
        action: 'webhook-deliveries-dropped',
        target: { type: 'webhook', id: hook.id, label: hook.url },
        workspaceId,
        detail: { waiting: MAX_PENDING_DELIVERIES },
      });
    const id = db.deliveries.queue({ webhookId: hook.id, event: translated.name });
    const payload = payloadOf(
      db,
      { id, event: translated.name },
      { workspaceId, fileId: event.scope.file, crId: event.scope.cr },
      event.actor,
      translated.data,
      origin,
    );
    db.deliveries.setPayload(id, JSON.stringify(payload));
    queued++;
  }
  return queued;
}

/** Queue deliveries for every event `listen` hears; `wake` starts the sender at once. */
export function startDispatching(
  db: Db,
  listen: (listener: (event: WorkflowEvent) => void) => () => void,
  origin: string | null,
  wake: () => void,
  log: Logger,
): () => void {
  return listen((event) => {
    try {
      if (dispatch(db, event, origin)) wake();
    } catch (error) {
      log.error('Could not queue webhook deliveries', { event: event.type, ...errorFields(error) });
    }
  });
}
