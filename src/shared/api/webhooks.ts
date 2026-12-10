/**
 * Webhooks (D19): a workspace can tell another system what happens in it.
 * Each delivery is a POST of JSON, signed with HMAC-SHA256 under the
 * webhook's secret, sent from a queue kept in the database with retries.
 *
 * Only owners manage webhooks, and only from a signed-in browser (D7): an API
 * token can neither read nor change them. The secret is shown once, when the
 * webhook is made or its secret is replaced.
 *
 * What a receiver gets:
 * - `Content-Type: application/json`, the body a `WebhookPayload`
 * - `X-Countersign-Event`: the event, as in the body
 * - `X-Countersign-Delivery`: the delivery id; a redelivery has a new one
 * - `X-Countersign-Timestamp`: when it was sent, in Unix seconds
 * - `X-Countersign-Signature`: `sha256=` and the hex HMAC-SHA256, under the
 *   secret, of the timestamp, a full stop and the exact body bytes
 *   (`${timestamp}.${body}`)
 * - `User-Agent: Countersign-Webhook`
 * A 2xx status within 10 seconds, the address's lookup included, counts as
 * delivered; reading the answer stops after about its first 1 KB or at that
 * limit, and the connection is closed.
 * Redirects are not followed and count as a failure. Delivery is at least
 * once: a receiver should drop a delivery id it has seen already, and one
 * whose timestamp is more than 5 minutes old.
 */
import { z } from 'zod';
import { Id, IdParam, Ok, PageQuery, Revision, Timestamp, UserId, page } from './common';
import { endpoint } from './endpoint';
import { withPeople } from './records';

export const WebhookEvent = z.enum([
  /** a change request was opened */
  'change_request.opened',
  /** a new version was added to the draft under review */
  'change_request.updated',
  'change_request.closed',
  'change_request.reopened',
  'change_request.merged',
  /** an approval or a request for changes */
  'review.submitted',
  /** a comment or a reply */
  'comment.created',
  /** a check finished on a change request, built in or reported */
  'check.completed',
  /** a file was added to the workspace */
  'file.created',
]);
export type WebhookEvent = z.infer<typeof WebhookEvent>;

/** `ping` is sent only by `pingWebhook`, whatever the webhook's events. */
export const DeliveredEvent = z.union([WebhookEvent, z.literal('ping')]);
export type DeliveredEvent = z.infer<typeof DeliveredEvent>;

/** At most this many webhooks per workspace. */
export const MAX_WEBHOOKS = 20;

/**
 * At most this many deliveries of one webhook wait to be sent. Beyond it a
 * ping or a redelivery is refused (429); an event is still queued, and the
 * oldest waiting delivery is marked failed to make room.
 */
export const MAX_PENDING_DELIVERIES = 100;

/** A webhook's log keeps its newest this many deliveries, for at most 30 days. */
export const KEEP_DELIVERIES = 1000;

/**
 * The server turns a webhook off when this many tries in a row have failed
 * and the first of them was more than `DISABLE_AFTER_HOURS` ago.
 */
export const DISABLE_AFTER_FAILURES = 20;
export const DISABLE_AFTER_HOURS = 24;

/** Pings and redeliveries one person may ask for: `max` in `minutes`, then 429. */
export const SENDS_PER_PERSON = { max: 60, minutes: 15 };

/**
 * Where deliveries go: an absolute http or https URL with no user name or
 * password in it. Unless the operator allows it
 * (`COUNTERSIGN_WEBHOOKS_ALLOW_PRIVATE`), a URL whose host is or resolves to a
 * private, loopback or link-local address is refused when it is saved, and
 * again every time a delivery is sent.
 */
export const WebhookUrl = z
  .string()
  .trim()
  .max(2000)
  .pipe(z.url({ protocol: /^https?$/, error: 'must be an http or https URL' }));

export const Webhook = z.object({
  id: Id,
  workspaceId: Id,
  url: z.string(),
  /** what it is for, in the owner's words */
  description: z.string(),
  events: z.array(WebhookEvent),
  /** a webhook that is not active is kept, with its log, but sent nothing */
  active: z.boolean(),
  /**
   * when the server turned it off after a long run of failures
   * (`DISABLE_AFTER_FAILURES`); null unless it did. Making it active again
   * clears it.
   */
  disabledAt: Timestamp.nullable(),
  /** why the server turned it off, in its own words; null unless it did */
  disabledReason: z.string().nullable(),
  createdBy: UserId,
  createdAt: Timestamp,
  /** goes up with each change of its settings: a change names the one it was based on */
  revision: z.number().int().positive(),
  /**
   * events not sent because `MAX_PENDING_DELIVERIES` were already waiting, since `droppedSince`;
   * 0 once a delivery succeeds with nothing left waiting
   */
  droppedCount: z.number().int().min(0),
  /** when the first of those was dropped; null while none is counted */
  droppedSince: Timestamp.nullable(),
  /** the newest delivery's outcome, null before the first */
  lastDelivery: z
    .object({ status: z.enum(['pending', 'delivered', 'failed']), at: Timestamp })
    .nullable(),
});
export type Webhook = z.infer<typeof Webhook>;

/** Returned once, when a webhook is made or its secret replaced: keep `secret`, it is not shown again. */
export const WebhookWithSecret = z.object({
  webhook: Webhook,
  /** `whsec_` and 43 characters; sign-check every delivery with it */
  secret: z.string(),
});
export type WebhookWithSecret = z.infer<typeof WebhookWithSecret>;

export const CreateWebhookBody = z.strictObject({
  url: WebhookUrl,
  description: z.string().trim().max(200).default(''),
  events: z.array(WebhookEvent).min(1, 'must name at least one event').max(20),
  active: z.boolean().default(true),
});
export type CreateWebhookBody = z.infer<typeof CreateWebhookBody>;

/**
 * Fields left out keep their value. `active: true` also clears `disabledAt`.
 * `revision`: of the webhook the change was made on. If it has changed since
 * (by someone else, or the server turning it off), 409 `changed_since_shown`
 * and nothing is changed.
 */
export const UpdateWebhookBody = z.strictObject({
  revision: Revision,
  url: WebhookUrl.optional(),
  description: z.string().trim().max(200).optional(),
  events: z.array(WebhookEvent).min(1, 'must name at least one event').max(20).optional(),
  active: z.boolean().optional(),
});
export type UpdateWebhookBody = z.infer<typeof UpdateWebhookBody>;

/**
 * `pending`: waiting for its first try or a retry (`nextAttemptAt`).
 * `delivered`: answered 2xx. `failed`: every try failed, or the target was
 * refused; it is not tried again unless redelivered.
 */
export const DeliveryStatus = z.enum(['pending', 'delivered', 'failed']);

/** A failed delivery is tried again after 1, 5, 30 minutes, 2 and 6 hours: six tries in all. */
export const MAX_DELIVERY_ATTEMPTS = 6;

export const WebhookDelivery = z.object({
  id: Id,
  webhookId: Id,
  event: DeliveredEvent,
  status: DeliveryStatus,
  attempts: z.number().int().min(0),
  /** the HTTP status of the latest answer, null if there was none */
  responseStatus: z.number().int().nullable(),
  /**
   * why the latest try failed, in the server's own words (for example "The
   * address is private" or "No answer within 10 seconds"); never the
   * receiver's text
   */
  error: z.string().nullable(),
  /** how long the latest try took */
  durationMs: z.number().int().min(0).nullable(),
  createdAt: Timestamp,
  lastAttemptAt: Timestamp.nullable(),
  nextAttemptAt: Timestamp.nullable(),
  /** set on a redelivery: the delivery it repeats */
  redeliveryOf: Id.nullable(),
});
export type WebhookDelivery = z.infer<typeof WebhookDelivery>;

/** One delivery with the exact body that was sent. */
export const WebhookDeliveryDetail = WebhookDelivery.extend({
  payload: z.string(),
});
export type WebhookDeliveryDetail = z.infer<typeof WebhookDeliveryDetail>;

/**
 * The body of every delivery. `data` holds ids and short labels only, never
 * file contents; fetch more through the API with a token.
 */
export const WebhookPayload = z.object({
  event: DeliveredEvent,
  /** the delivery id, as in `X-Countersign-Delivery` */
  deliveryId: Id,
  at: Timestamp,
  workspace: z.object({ id: Id, name: z.string() }),
  /** who did it; null for what the system did */
  actor: z.object({ id: UserId, name: z.string() }).nullable(),
  data: z.object({
    file: z.object({ id: Id, name: z.string() }).optional(),
    changeRequest: z
      .object({ id: Id, number: z.number().int(), title: z.string(), status: z.string() })
      .optional(),
    review: z.object({ state: z.string() }).optional(),
    comment: z.object({ id: Id, parentId: Id.nullable() }).optional(),
    check: z.object({ name: z.string(), status: z.string(), versionId: Id }).optional(),
    version: z.object({ id: Id, number: z.number().int() }).optional(),
    /** a link to the page in the app, when the instance has a base URL */
    url: z.string().optional(),
  }),
});
export type WebhookPayload = z.infer<typeof WebhookPayload>;

const WorkspaceParams = z.object({ id: IdParam });
const WebhookParams = z.object({ id: IdParam });

export const listWebhooks = endpoint({
  method: 'GET',
  path: '/workspaces/:id/webhooks',
  summary: "A workspace's webhooks, oldest first (at most `MAX_WEBHOOKS`)",
  access: 'session',
  params: WorkspaceParams,
  response: withPeople(z.object({ items: z.array(Webhook) })),
});

export const createWebhook = endpoint({
  method: 'POST',
  path: '/workspaces/:id/webhooks',
  summary: 'Add a webhook; its secret is in the answer, once',
  access: 'session',
  params: WorkspaceParams,
  body: CreateWebhookBody,
  response: WebhookWithSecret,
});

export const updateWebhook = endpoint({
  method: 'PATCH',
  path: '/webhooks/:id',
  summary: "Change a webhook's address, events, description or whether it is active",
  access: 'session',
  params: WebhookParams,
  body: UpdateWebhookBody,
  response: Webhook,
});

/** Its log goes with it. Deliveries still queued are not sent. */
export const deleteWebhook = endpoint({
  method: 'DELETE',
  path: '/webhooks/:id',
  summary: 'Delete a webhook and its log',
  access: 'session',
  params: WebhookParams,
  response: Ok,
});

/**
 * Names the webhook's `revision` as it was shown: two people replacing the
 * secret at once would each be shown one, and one of them would set up a
 * secret that no longer works. A stale revision is refused (409
 * `changed_since_shown`).
 */
export const RotateWebhookSecretBody = z.strictObject({ revision: Revision });
export type RotateWebhookSecretBody = z.infer<typeof RotateWebhookSecretBody>;

/** The old secret stops working at once. */
export const rotateWebhookSecret = endpoint({
  method: 'POST',
  path: '/webhooks/:id/secret',
  summary: "Replace a webhook's secret; the new one is in the answer, once",
  access: 'session',
  params: WebhookParams,
  body: RotateWebhookSecretBody,
  response: WebhookWithSecret,
});

/**
 * Queues a `ping` delivery now, active or not; the answer is the queued
 * delivery. Refused (429) beyond `SENDS_PER_PERSON` or `MAX_PENDING_DELIVERIES`.
 */
export const pingWebhook = endpoint({
  method: 'POST',
  path: '/webhooks/:id/ping',
  summary: 'Send a test delivery',
  access: 'session',
  params: WebhookParams,
  response: WebhookDelivery,
});

/** Newest first; kept for 30 days, the newest `KEEP_DELIVERIES` at most. */
export const listWebhookDeliveries = endpoint({
  method: 'GET',
  path: '/webhooks/:id/deliveries',
  summary: "A webhook's deliveries, a page at a time, newest first",
  access: 'session',
  params: WebhookParams,
  query: PageQuery,
  response: page(WebhookDelivery),
});

export const getWebhookDelivery = endpoint({
  method: 'GET',
  path: '/webhook-deliveries/:id',
  summary: 'One delivery, with the body that was sent',
  access: 'session',
  params: z.object({ id: IdParam }),
  response: WebhookDeliveryDetail,
});

/**
 * Queues the same event again as a new delivery (with its own id), which the
 * answer is. Refused (429) as `pingWebhook` is.
 */
export const redeliverWebhookDelivery = endpoint({
  method: 'POST',
  path: '/webhook-deliveries/:id/redeliver',
  summary: 'Send a delivery again',
  access: 'session',
  params: z.object({ id: IdParam }),
  response: WebhookDelivery,
});
