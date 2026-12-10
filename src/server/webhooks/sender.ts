/**
 * Sends queued webhook deliveries (D19): each a POST of its payload, signed
 * with HMAC-SHA256 under the webhook's secret over its timestamp and body, to
 * the address checked by address.ts, with no redirects followed. Each try has
 * one 10-second limit, from looking up the address to the end of the answer,
 * and reading stops once MAX_ANSWER_BYTES of it have come; the connection is
 * then closed.
 * A few are sent at once, never two for one person's webhooks, and the people
 * who made them take turns, so one person's slow receivers or long queues hold
 * up nobody else. A webhook whose receiver did not answer in time is held back
 * before its next try, 1 minute after the first and doubling to an hour, so it
 * stops taking turns while it does not answer.
 *
 * A failure is tried again after 1, 5 and 30 minutes, 2 and 6 hours. A
 * webhook whose tries keep failing for long is turned off, and audited. The
 * receiver's answer is never stored or logged beyond its status code.
 */
import { createHmac } from 'node:crypto';
import http from 'node:http';
import https from 'node:https';
import type { LookupFunction } from 'node:net';
import {
  DISABLE_AFTER_FAILURES,
  DISABLE_AFTER_HOURS,
  KEEP_DELIVERIES,
  MAX_DELIVERY_ATTEMPTS,
} from '../../shared/api/webhooks';
import { audit } from '../auth/audit';
import type { Db } from '../db';
import type { DeliveryRow, WebhookRow } from '../db/tables/webhooks';
import { errorFields, type Logger } from '../log';
import { open } from '../secret-box';
import { resolveTarget, TargetRefused } from './address';

const MINUTE_MS = 60_000;
/** The wait before each retry; one fewer than MAX_DELIVERY_ATTEMPTS. */
export const RETRY_AFTER_MS = [1, 5, 30, 120, 360].map((m) => m * MINUTE_MS);
const TIMEOUT_MS = 10_000;
/** At most this many deliveries are sent at once, and never two for one person's webhooks. */
export const CONCURRENCY = 4;
/** Reading a receiver's answer stops once this much has come; the connection is then closed. */
export const MAX_ANSWER_BYTES = 1024;
const POLL_MS = 5_000;
/** How long a webhook that timed out is held back: doubling with each failure in a row, to this. */
export const HOLD_MAX_MS = 60 * MINUTE_MS;
/** Deliveries are kept this long, then forgotten. */
const KEEP_MS = 30 * 24 * 60 * MINUTE_MS;
const PRUNE_EVERY_MS = MINUTE_MS;

export interface SenderSettings {
  allowPrivate: boolean;
  /** the limit on one try; 10 seconds unless a test says otherwise */
  timeoutMs?: number;
}

/** What one try came to. */
export interface Attempt {
  ok: boolean;
  responseStatus: number | null;
  error: string | null;
  durationMs: number;
  /** a refused address will not become allowed by waiting */
  final: boolean;
  /** the receiver did not answer within the deadline */
  timedOut?: boolean;
}

/** `X-Countersign-Signature` for `body` sent at `timestamp` (Unix seconds). */
export function signature(secret: string, timestamp: number, body: string): string {
  return `sha256=${createHmac('sha256', secret).update(`${timestamp}.${body}`).digest('hex')}`;
}

/** What an answer with `status` comes to. */
function answered(status: number): Omit<Attempt, 'durationMs'> {
  const ok = status >= 200 && status < 300;
  return {
    ok,
    responseStatus: status,
    error: ok
      ? null
      : status >= 300 && status < 400
        ? 'The receiver answered with a redirect, which is not followed.'
        : `The receiver answered ${status}.`,
    final: false,
  };
}

/**
 * POST `body` to `url`, connecting only to the checked address, within one
 * deadline for the whole exchange. `signal` ends it early, as a failure.
 */
export function post(
  url: string,
  body: string,
  headers: Record<string, string>,
  settings: SenderSettings,
  signal?: AbortSignal,
): Promise<Attempt> {
  const started = Date.now();
  const timeoutMs = settings.timeoutMs ?? TIMEOUT_MS;
  return new Promise<Attempt>((resolve, reject) => {
    let request: http.ClientRequest | undefined;
    /** the answer's status, once its head is in */
    let status: number | null = null;
    let settled = false;
    const finish = (a: Omit<Attempt, 'durationMs'>): void => {
      if (settled) return;
      settled = true;
      clearTimeout(deadline);
      signal?.removeEventListener('abort', stop);
      request?.destroy();
      resolve({ ...a, durationMs: Date.now() - started });
    };
    const failed = (error: string): void =>
      finish({ ok: false, responseStatus: null, error, final: false });
    // an answer whose head came in time counts, however slowly the rest comes
    const deadline = setTimeout(
      () =>
        status === null
          ? finish({
              ok: false,
              responseStatus: null,
              error: `No answer within ${timeoutMs / 1000} seconds.`,
              final: false,
              timedOut: true,
            })
          : finish(answered(status)),
      timeoutMs,
    );
    const stop = (): void => failed('The server stopped before the receiver answered.');
    if (signal?.aborted) return stop();
    signal?.addEventListener('abort', stop, { once: true });

    resolveTarget(url, settings.allowPrivate).then(
      (target) => {
        if (settled) return;
        const pinned: LookupFunction = (_host, options, callback) => {
          if (options.all) callback(null, [{ address: target.address, family: target.family }]);
          else callback(null, target.address, target.family);
        };
        const parsed = new URL(url);
        const client = parsed.protocol === 'https:' ? https : http;
        request = client.request(
          parsed,
          {
            method: 'POST',
            lookup: pinned,
            // a connection of its own, closed after the try, never kept for another
            agent: false,
            headers: { ...headers, 'Content-Length': String(Buffer.byteLength(body)) },
          },
          (response) => {
            const got = response.statusCode ?? 0;
            status = got;
            let read = 0;
            response.on('data', (chunk: Buffer) => {
              read += chunk.length;
              if (read >= MAX_ANSWER_BYTES) finish(answered(got));
            });
            response.on('end', () => finish(answered(got)));
            response.on('error', () => finish(answered(got)));
          },
        );
        request.on('error', () => failed('Could not connect to the receiver.'));
        request.end(body);
      },
      (error: unknown) => {
        if (error instanceof TargetRefused)
          finish({ ok: false, responseStatus: null, error: error.message, final: true });
        else {
          settled = true;
          clearTimeout(deadline);
          signal?.removeEventListener('abort', stop);
          reject(error);
        }
      },
    );
  });
}

/**
 * Count a try's outcome against its webhook, and turn the webhook off when
 * its tries have failed long enough.
 */
function countOutcome(db: Db, hook: WebhookRow, ok: boolean, now: number): void {
  if (ok) {
    if (hook.consecutiveFailures) db.webhooks.succeeded(hook.id);
    return;
  }
  const run = db.webhooks.failed(hook.id, new Date(now).toISOString());
  if (!run || !hook.active || run.count < DISABLE_AFTER_FAILURES) return;
  if (now - Date.parse(run.since) < DISABLE_AFTER_HOURS * 60 * MINUTE_MS) return;
  const at = new Date(now).toISOString();
  const reason = `Turned off after ${run.count} tries in a row failed, the first at ${run.since}.`;
  db.webhooks.disable(hook.id, at, reason);
  db.deliveries.dropPending(
    hook.id,
    0,
    'Not sent: the webhook was turned off after failing too long.',
  );
  audit(db, null, null, {
    action: 'webhook-disabled',
    target: { type: 'webhook', id: hook.id, label: hook.url },
    workspaceId: hook.workspaceId,
    detail: { failures: run.count, since: run.since },
  });
}

/**
 * Try one delivery now and record the outcome. If `signal` ends it (the
 * server is stopping), nothing is recorded: the claim runs out and it is sent
 * again later.
 */
export async function attempt(
  db: Db,
  delivery: DeliveryRow,
  secretKey: string,
  settings: SenderSettings,
  now = Date.now(),
  signal?: AbortSignal,
): Promise<Attempt> {
  const hook = db.webhooks.get(delivery.webhookId);
  if (!hook) return { ok: false, responseStatus: null, error: null, durationMs: 0, final: true };
  const secret = open(hook.secret, secretKey);
  const sentAt = Math.floor(Date.now() / 1000);
  const result = await post(
    hook.url,
    delivery.payload,
    {
      'Content-Type': 'application/json',
      'User-Agent': 'Countersign-Webhook',
      'X-Countersign-Event': delivery.event,
      'X-Countersign-Delivery': String(delivery.id),
      'X-Countersign-Timestamp': String(sentAt),
      'X-Countersign-Signature': signature(secret, sentAt, delivery.payload),
    },
    settings,
    signal,
  );
  if (signal?.aborted) return result;
  const tries = delivery.attempts + 1;
  const wait =
    result.ok || result.final || tries >= MAX_DELIVERY_ATTEMPTS
      ? undefined
      : RETRY_AFTER_MS[tries - 1];
  db.tx(() => {
    // closed while it was in flight (the webhook was turned off): what the try did is recorded on
    // the closed delivery, and nothing counts towards the webhook's failures
    const recorded = db.deliveries.attempted(delivery.id, {
      status: result.ok ? 'delivered' : wait === undefined ? 'failed' : 'pending',
      responseStatus: result.responseStatus,
      error: result.error,
      durationMs: result.durationMs,
      next: wait === undefined ? null : new Date(now + wait).toISOString(),
    });
    if (!recorded) {
      db.deliveries.attemptedAfterClose(delivery.id, result);
      return;
    }
    // read again: a try of another of its deliveries may have counted since
    const current = db.webhooks.get(hook.id);
    if (!current) return;
    countOutcome(db, current, result.ok, now);
    if (result.timedOut) {
      const failures = db.webhooks.get(hook.id)?.consecutiveFailures ?? 1;
      const hold = Math.min(HOLD_MAX_MS, MINUTE_MS * 2 ** Math.min(failures - 1, 6));
      db.webhooks.hold(hook.id, new Date(now + hold).toISOString());
    }
  });
  return result;
}

/**
 * Sends due deliveries, CONCURRENCY at once and one per person whose
 * webhooks they are, taking people in turn so nobody's queue starves the rest.
 */
class Lanes {
  /** the try in flight for each person who has one */
  private readonly sending = new Map<string, Promise<void>>();
  /** the person served last */
  private last = '';
  private readonly stopping = new AbortController();

  constructor(
    private readonly db: Db,
    private readonly settings: SenderSettings,
    private readonly log: Logger,
    private readonly clock: () => number,
    /** called when a try ends, to fill its lane again */
    private readonly onDone: () => void = () => undefined,
  ) {}

  get busy(): number {
    return this.sending.size;
  }

  get stopped(): boolean {
    return this.stopping.signal.aborted;
  }

  /** Start what is due, as far as there is room. Returns how many were started. */
  fill(): number {
    let started = 0;
    while (this.sending.size < CONCURRENCY && !this.stopped) {
      const now = this.clock();
      const at = new Date(now).toISOString();
      // a wait that ends later than its own length from now is one the clock went back on: it is over
      const waits = {
        held: new Date(now + HOLD_MAX_MS).toISOString(),
        retry: new Date(now + Math.max(...RETRY_AFTER_MS)).toISOString(),
      };
      const delivery = this.db.deliveries.nextDue(at, [...this.sending.keys()], this.last, waits);
      if (!delivery) break;
      // claimed for the length of one try, so another pass does not send it again meanwhile
      const timeoutMs = this.settings.timeoutMs ?? TIMEOUT_MS;
      const until = new Date(now + 2 * timeoutMs + MINUTE_MS).toISOString();
      if (!this.db.deliveries.claim(delivery.id, at, until, waits.retry)) continue;
      this.last = delivery.createdBy;
      const key = this.db.instanceKeys.get('secret-box');
      const sent = attempt(this.db, delivery, key, this.settings, now, this.stopping.signal)
        .then(
          () => undefined,
          (error: unknown) => {
            if (!this.stopped)
              this.log.error('A webhook delivery failed unexpectedly', {
                deliveryId: delivery.id,
                ...errorFields(error),
              });
          },
        )
        .finally(() => {
          this.sending.delete(delivery.createdBy);
          this.onDone();
        });
      this.sending.set(delivery.createdBy, sent);
      started++;
    }
    return started;
  }

  /** Wait until a try in flight ends. */
  async settle(): Promise<void> {
    await Promise.race(this.sending.values());
  }

  /** Start nothing more, and end the tries in flight without recording them. */
  stop(): void {
    this.stopping.abort();
  }
}

/** Send everything due at `now`, and wait for it. Returns how many were tried. */
export async function sendDue(
  db: Db,
  settings: SenderSettings,
  log: Logger,
  now = Date.now(),
): Promise<number> {
  const lanes = new Lanes(db, settings, log, () => now);
  let tried = 0;
  for (;;) {
    tried += lanes.fill();
    if (!lanes.busy) return tried;
    await lanes.settle();
  }
}

/** Forget what the log keeps no longer: older than 30 days, or past each webhook's newest. */
export function pruneLog(db: Db, now = Date.now()): number {
  return db.deliveries.prune(new Date(now - KEEP_MS).toISOString(), KEEP_DELIVERIES);
}

export interface Sender {
  /** Look for due deliveries now rather than at the next poll. */
  wake(): void;
  stop(): void;
}

export function startSender(db: Db, settings: SenderSettings, log: Logger): Sender {
  let prunedAt = 0;
  const tick = (): void => {
    if (lanes.stopped) return;
    try {
      lanes.fill();
      if (Date.now() - prunedAt >= PRUNE_EVERY_MS) {
        prunedAt = Date.now();
        pruneLog(db);
      }
    } catch (error) {
      log.error('The webhook sender stopped a pass', errorFields(error));
    }
  };
  const lanes = new Lanes(db, settings, log, Date.now, tick);
  const timer = setInterval(tick, POLL_MS);
  timer.unref();
  return {
    wake: () => setImmediate(tick),
    stop: () => {
      clearInterval(timer);
      lanes.stop();
    },
  };
}
