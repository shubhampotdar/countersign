/**
 * Sends queued webhook deliveries (D19): each a POST of its payload, signed
 * with HMAC-SHA256 under the webhook's secret, to the address checked by
 * address.ts, with no redirects followed and a 10-second limit. A failure is
 * tried again after 1, 5 and 30 minutes, 2 and 6 hours. The receiver's answer
 * is never stored or logged beyond its status code.
 */
import { createHmac } from 'node:crypto';
import http from 'node:http';
import https from 'node:https';
import type { LookupFunction } from 'node:net';
import { MAX_DELIVERY_ATTEMPTS } from '../../shared/api/webhooks';
import type { Db } from '../db';
import type { DeliveryRow } from '../db/tables/webhooks';
import { errorFields, type Logger } from '../log';
import { open } from '../secret-box';
import { resolveTarget, TargetRefused } from './address';

const MINUTE_MS = 60_000;
/** The wait before each retry; one fewer than MAX_DELIVERY_ATTEMPTS. */
export const RETRY_AFTER_MS = [1, 5, 30, 120, 360].map((m) => m * MINUTE_MS);
const TIMEOUT_MS = 10_000;
const BATCH = 20;
const POLL_MS = 5_000;
/** Deliveries are kept this long, then forgotten. */
const KEEP_MS = 30 * 24 * 60 * MINUTE_MS;

export interface SenderSettings {
  allowPrivate: boolean;
}

/** What one try came to. */
export interface Attempt {
  ok: boolean;
  responseStatus: number | null;
  error: string | null;
  durationMs: number;
  /** a refused address will not become allowed by waiting */
  final: boolean;
}

export function signature(secret: string, body: string): string {
  return `sha256=${createHmac('sha256', secret).update(body).digest('hex')}`;
}

/** POST `body` to `url`, connecting only to the checked address. */
export async function post(
  url: string,
  body: string,
  headers: Record<string, string>,
  settings: SenderSettings,
): Promise<Attempt> {
  const started = Date.now();
  const done = (a: Omit<Attempt, 'durationMs'>): Attempt => ({
    ...a,
    durationMs: Date.now() - started,
  });
  let target: { address: string; family: 4 | 6 };
  try {
    target = await resolveTarget(url, settings.allowPrivate);
  } catch (error) {
    if (error instanceof TargetRefused)
      return done({ ok: false, responseStatus: null, error: error.message, final: true });
    throw error;
  }
  const pinned: LookupFunction = (_host, options, callback) => {
    if (options.all) callback(null, [{ address: target.address, family: target.family }]);
    else callback(null, target.address, target.family);
  };
  const parsed = new URL(url);
  const client = parsed.protocol === 'https:' ? https : http;
  return new Promise<Attempt>((resolve) => {
    const request = client.request(
      parsed,
      {
        method: 'POST',
        lookup: pinned,
        timeout: TIMEOUT_MS,
        headers: { ...headers, 'Content-Length': String(Buffer.byteLength(body)) },
      },
      (response) => {
        // the answer's body is not read beyond what it takes to close
        response.resume();
        const status = response.statusCode ?? 0;
        const ok = status >= 200 && status < 300;
        resolve(
          done({
            ok,
            responseStatus: status,
            error: ok
              ? null
              : status >= 300 && status < 400
                ? 'The receiver answered with a redirect, which is not followed.'
                : `The receiver answered ${status}.`,
            final: false,
          }),
        );
      },
    );
    request.on('timeout', () => request.destroy(new Error('timeout')));
    request.on('error', (error) =>
      resolve(
        done({
          ok: false,
          responseStatus: null,
          error:
            error.message === 'timeout'
              ? `No answer within ${TIMEOUT_MS / 1000} seconds.`
              : 'Could not connect to the receiver.',
          final: false,
        }),
      ),
    );
    request.end(body);
  });
}

/** Try one delivery now and record the outcome. */
export async function attempt(
  db: Db,
  delivery: DeliveryRow,
  secretKey: string,
  settings: SenderSettings,
  now = Date.now(),
): Promise<Attempt> {
  const hook = db.webhooks.get(delivery.webhookId);
  if (!hook) return { ok: false, responseStatus: null, error: null, durationMs: 0, final: true };
  const secret = open(hook.secret, secretKey);
  const result = await post(
    hook.url,
    delivery.payload,
    {
      'Content-Type': 'application/json',
      'User-Agent': 'Countersign-Webhook',
      'X-Countersign-Event': delivery.event,
      'X-Countersign-Delivery': String(delivery.id),
      'X-Countersign-Signature': signature(secret, delivery.payload),
    },
    settings,
  );
  const tries = delivery.attempts + 1;
  const wait =
    result.ok || result.final || tries >= MAX_DELIVERY_ATTEMPTS
      ? undefined
      : RETRY_AFTER_MS[tries - 1];
  db.deliveries.attempted(delivery.id, {
    status: result.ok ? 'delivered' : wait === undefined ? 'failed' : 'pending',
    responseStatus: result.responseStatus,
    error: result.error,
    durationMs: result.durationMs,
    next: wait === undefined ? null : new Date(now + wait).toISOString(),
  });
  return result;
}

/** One pass over the deliveries that are due. */
export async function sendDue(
  db: Db,
  settings: SenderSettings,
  log: Logger,
  now = Date.now(),
): Promise<number> {
  const key = db.instanceKeys.get('secret-box');
  let tried = 0;
  const at = new Date(now).toISOString();
  for (const delivery of db.deliveries.due(at, BATCH)) {
    // claimed for the length of one try, so a second pass does not send it again meanwhile
    const until = new Date(now + 2 * TIMEOUT_MS + MINUTE_MS).toISOString();
    if (!db.deliveries.claim(delivery.id, at, until)) continue;
    try {
      await attempt(db, delivery, key, settings, now);
    } catch (error) {
      log.error('A webhook delivery failed unexpectedly', {
        deliveryId: delivery.id,
        ...errorFields(error),
      });
    }
    tried++;
  }
  return tried;
}

export interface Sender {
  /** Look for due deliveries now rather than at the next poll. */
  wake(): void;
  stop(): void;
}

export function startSender(db: Db, settings: SenderSettings, log: Logger): Sender {
  let busy = false;
  let again = false;
  const tick = async (): Promise<void> => {
    if (busy) {
      again = true;
      return;
    }
    busy = true;
    try {
      do {
        again = false;
        await sendDue(db, settings, log);
      } while (again);
      db.deliveries.prune(new Date(Date.now() - KEEP_MS).toISOString());
    } catch (error) {
      log.error('The webhook sender stopped a pass', errorFields(error));
    } finally {
      busy = false;
    }
  };
  const timer = setInterval(() => void tick(), POLL_MS);
  timer.unref();
  return {
    wake: () => setImmediate(() => void tick()),
    stop: () => clearInterval(timer),
  };
}
