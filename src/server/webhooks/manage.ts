/**
 * Managing a workspace's webhooks (D19): made, changed, deleted, their
 * secret replaced, pinged, and deliveries sent again. The address is checked
 * when it is saved and again before every delivery (address.ts). The secret
 * is kept sealed with the instance's key and shown once (secret-box.ts).
 */
import {
  type CreateWebhookBody,
  MAX_PENDING_DELIVERIES,
  MAX_WEBHOOKS,
  type UpdateWebhookBody,
  type Webhook,
  type WebhookDelivery,
  type WebhookDeliveryDetail,
  type WebhookPayload,
  type WebhookWithSecret,
} from '../../shared/api/webhooks';
import { newSecret } from '../auth/secrets';
import type { Db } from '../db';
import type { DeliveryRow, WebhookRow } from '../db/tables/webhooks';
import { HttpError } from '../errors';
import { seal } from '../secret-box';
import { timestamp } from '../db/time';
import type { WebhookControl } from '../background';
import { settle, stillAllowed } from '../work/request-context';
import { resolveTarget, TargetRefused } from './address';
import { payloadOf } from './dispatch';

/** What every webhook secret starts with, so one found in a log or a file is recognised. */
export const SECRET_PREFIX = 'whsec_';

export function webhookView(db: Db, row: WebhookRow): Webhook {
  const latest = db.deliveries.latest(row.id);
  return {
    id: row.id,
    workspaceId: row.workspaceId,
    url: row.url,
    description: row.description,
    events: JSON.parse(row.events),
    active: row.active,
    disabledAt: row.disabledAt,
    disabledReason: row.disabledReason,
    droppedCount: row.droppedCount,
    droppedSince: row.droppedSince,
    createdBy: row.createdBy,
    createdAt: row.createdAt,
    revision: row.revision,
    lastDelivery: latest
      ? { status: latest.status, at: latest.lastAttemptAt ?? latest.createdAt }
      : null,
  };
}

export function deliveryView(row: DeliveryRow): WebhookDelivery {
  return {
    id: row.id,
    webhookId: row.webhookId,
    event: row.event as WebhookDelivery['event'],
    status: row.status,
    attempts: row.attempts,
    responseStatus: row.responseStatus,
    error: row.error,
    durationMs: row.durationMs,
    createdAt: row.createdAt,
    lastAttemptAt: row.lastAttemptAt,
    nextAttemptAt: row.nextAttemptAt,
    redeliveryOf: row.redeliveryOf,
  };
}

export function deliveryDetail(row: DeliveryRow): WebhookDeliveryDetail {
  return { ...deliveryView(row), payload: row.payload };
}

/** Refuse an address deliveries could not be sent to, naming the field. */
async function checkTarget(url: string, control: WebhookControl): Promise<void> {
  try {
    await resolveTarget(url, control.allowPrivate);
  } catch (error) {
    if (!(error instanceof TargetRefused)) throw error;
    throw new HttpError('invalid_request', `Deliveries cannot be sent there: ${error.message}`, {
      fields: [{ path: 'url', message: error.message }],
    });
  }
}

/** A new secret, sealed for the database and plain to show once. */
function freshSecret(db: Db): { plain: string; sealed: string } {
  const plain = `${SECRET_PREFIX}${newSecret()}`;
  return { plain, sealed: seal(plain, db.instanceKeys.get('secret-box')) };
}

export async function createWebhook(
  db: Db,
  control: WebhookControl,
  workspaceId: number,
  body: CreateWebhookBody,
  actor: string,
): Promise<WebhookWithSecret> {
  await checkTarget(body.url, control);
  return db.immediate(() => {
    // the person may have lost the right to do this while the name was looked up
    stillAllowed();
    // in the write: sealing it may make the instance's key, which goes with the webhook
    const secret = freshSecret(db);
    if (db.webhooks.count(workspaceId) >= MAX_WEBHOOKS)
      throw new HttpError(
        'conflict',
        `A workspace can have at most ${MAX_WEBHOOKS} webhooks. Delete one first.`,
        { reason: 'other' },
      );
    const id = db.webhooks.insert({
      workspaceId,
      url: body.url,
      description: body.description,
      events: JSON.stringify([...new Set(body.events)]),
      active: body.active,
      secret: secret.sealed,
      createdBy: actor,
    });
    const made = { webhook: webhookView(db, mustGet(db, id)), secret: secret.plain };
    // its place on the audit log goes with it (the route's onCommit)
    settle(made);
    return made;
  });
}

function mustGet(db: Db, id: number): WebhookRow {
  const row = db.webhooks.get(id);
  if (!row) throw new HttpError('not_found', 'Webhook not found');
  return row;
}

export async function updateWebhook(
  db: Db,
  control: WebhookControl,
  id: number,
  body: UpdateWebhookBody,
): Promise<Webhook> {
  if (body.url !== undefined) await checkTarget(body.url, control);
  db.tx(() => {
    stillAllowed();
    const row = mustGet(db, id);
    const changed = db.webhooks.update(
      id,
      {
        url: body.url ?? row.url,
        description: body.description ?? row.description,
        events: body.events ? JSON.stringify([...new Set(body.events)]) : row.events,
        active: body.active ?? row.active,
      },
      body.revision,
    );
    if (!changed)
      throw new HttpError('conflict', CHANGED_SINCE_SHOWN, { reason: 'changed_since_shown' });
    // turned off: it sends nothing more, and what waits is closed as not sent
    if (body.active === false && row.active)
      db.deliveries.dropPending(id, 0, 'Not sent: the webhook was turned off.');
    // turned on again, or pointed elsewhere: its failures so far no longer count (a PATCH that
    // changes nothing changes nothing, and a hold-back runs out when it would have)
    if ((body.active === true && !row.active) || (body.url !== undefined && body.url !== row.url))
      db.webhooks.clearFailures(id);
    settle(webhookView(db, mustGet(db, id)));
  });
  return webhookView(db, mustGet(db, id));
}

const CHANGED_SINCE_SHOWN =
  'This webhook changed since you opened it, so nothing was changed. Look at it again and make your change there.';

/** `revision`: as the person was shown it; a secret replaced since is not replaced again. */
export function replaceSecret(db: Db, id: number, revision?: number): WebhookWithSecret {
  return db.tx(() => {
    mustGet(db, id);
    const secret = freshSecret(db);
    if (!db.webhooks.setSecret(id, secret.sealed, revision))
      throw new HttpError('conflict', CHANGED_SINCE_SHOWN, { reason: 'changed_since_shown' });
    return { webhook: webhookView(db, mustGet(db, id)), secret: secret.plain };
  });
}

/**
 * Refuse a delivery asked for by hand when the webhook is turned off, or has
 * as many waiting as it may.
 */
function roomFor(db: Db, webhookId: number): void {
  if (!mustGet(db, webhookId).active)
    throw new HttpError(
      'conflict',
      'This webhook is turned off, so nothing is sent to it. Turn it on first.',
      { reason: 'webhook_inactive' },
    );
  if (db.deliveries.pendingCount(webhookId) >= MAX_PENDING_DELIVERIES)
    throw new HttpError(
      'rate_limited',
      `${MAX_PENDING_DELIVERIES} deliveries are already waiting to be sent to this webhook. Try again once they are sent.`,
      {},
      { retryAfterSeconds: 60 },
    );
}

/** Queue a `ping`, whatever the webhook's events, and wake the sender. */
export function ping(db: Db, control: WebhookControl, id: number, actor: string): WebhookDelivery {
  const row = mustGet(db, id);
  const deliveryId = db.tx(() => {
    roomFor(db, id);
    const queued = db.deliveries.queue({ webhookId: id, event: 'ping' });
    const payload = payloadOf(
      db,
      { id: queued, event: 'ping' },
      { workspaceId: row.workspaceId },
      actor,
      {},
      null,
    );
    db.deliveries.setPayload(queued, JSON.stringify(payload));
    return queued;
  });
  control.wake();
  return deliveryView(mustGetDelivery(db, deliveryId));
}

function mustGetDelivery(db: Db, id: number): DeliveryRow {
  const row = db.deliveries.get(id);
  if (!row) throw new HttpError('not_found', 'Delivery not found');
  return row;
}

/** Send a delivery again, as a new delivery with its own id and the same event and data. */
export function redeliver(db: Db, control: WebhookControl, id: number): WebhookDelivery {
  const original = mustGetDelivery(db, id);
  const deliveryId = db.tx(() => {
    roomFor(db, original.webhookId);
    const queued = db.deliveries.queue({
      webhookId: original.webhookId,
      event: original.event,
      redeliveryOf: original.id,
    });
    const payload = JSON.parse(original.payload) as WebhookPayload;
    db.deliveries.setPayload(
      queued,
      JSON.stringify({ ...payload, deliveryId: queued, at: timestamp() }),
    );
    return queued;
  });
  control.wake();
  return deliveryView(mustGetDelivery(db, deliveryId));
}
