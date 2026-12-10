/**
 * `Idempotency-Key` on the routes that store a version or merge (their
 * endpoints say `idempotent`). A client that lost an answer (it gave up
 * waiting, the connection dropped) asks again with the same key:
 *
 * - after a success, it gets that answer again, status and body, and nothing
 *   is done twice;
 * - while the first is still running, 409 `in_progress`: ask again shortly;
 * - with the same key on another request (route or body), 422 `key_reused`.
 *
 * A refusal changes nothing and is not kept: the key is let go, so asking
 * again runs the request again, as things are then. So is a failure on the
 * server's side (5xx, 429), where nothing was written. That also keeps out of
 * the store the sentences a refusal may carry from the file (a merge's
 * blockers and conflicts). Keys are kept for IDEMPOTENCY_HOURS, per person.
 */
import { createHash } from 'node:crypto';
import type { Request, Response } from 'express';
import { IDEMPOTENCY_HEADER, IDEMPOTENCY_HOURS, IDEMPOTENCY_KEY } from '../../shared/api/common';
import type { Db } from '../db';
import { HttpError } from '../errors';

const HOUR_MS = 60 * 60 * 1000;
/** Printable ASCII without spaces, as a client makes one (a UUID, random bytes in base64url). */
const KEY_SHAPE = new RegExp(`^[\\x21-\\x7e]{${IDEMPOTENCY_KEY.min},${IDEMPOTENCY_KEY.max}}$`);

/** The key a request carries, checked; undefined without one. */
export function keyOf(req: Request): string | undefined {
  const key = req.get(IDEMPOTENCY_HEADER);
  if (key === undefined) return undefined;
  if (!KEY_SHAPE.test(key))
    throw new HttpError(
      'invalid_request',
      `${IDEMPOTENCY_HEADER} must be ${IDEMPOTENCY_KEY.min} to ${IDEMPOTENCY_KEY.max} characters, without spaces.`,
      {
        fields: [
          {
            path: IDEMPOTENCY_HEADER,
            message: `must be ${IDEMPOTENCY_KEY.min} to ${IDEMPOTENCY_KEY.max} characters, without spaces`,
          },
        ],
      },
    );
  return key;
}

/** What makes two requests the same one: the route, its parameters, body and uploaded files. */
export function requestHash(
  route: string,
  params: unknown,
  body: unknown,
  files: Record<string, { sha256: string; name: string }>,
): string {
  const uploads = Object.entries(files)
    .toSorted(([a], [b]) => a.localeCompare(b))
    .map(([field, file]) => [field, file.sha256, file.name]);
  return createHash('sha256')
    .update(JSON.stringify([route, params, body, uploads]))
    .digest('hex');
}

/**
 * Before the handler: claim the key, or answer from what the first request
 * with it left (true: answered, the handler must not run). Once claimed, the
 * answer the handler sends is kept, or the key let go (see above).
 */
export function claimKey(
  db: Db,
  res: Response,
  claim: { userId: string; key: string; hash: string; now: number },
): boolean {
  const { userId, key, hash, now } = claim;
  const found = db.idempotency.begin(userId, key, hash, now, now + IDEMPOTENCY_HOURS * HOUR_MS);
  if (found.state === 'other-request')
    throw new HttpError(
      'key_reused',
      `This ${IDEMPOTENCY_HEADER} was used for a different request. Make a new key for each change.`,
    );
  if (found.state === 'running')
    throw new HttpError(
      'conflict',
      'The first request with this key is still being worked on. Ask again in a moment for its answer.',
      { reason: 'in_progress' },
    );
  if (found.state === 'done') {
    res.setHeader('Idempotent-Replay', 'true');
    res.status(found.status).type('application/json').send(found.body);
    return true;
  }
  // whatever answers it, the error handler included, answers through send
  const send = res.send.bind(res);
  let settled = false;
  res.send = (body?: unknown) => {
    if (!settled) {
      settled = true;
      const status = res.statusCode;
      if (status >= 200 && status < 300) db.idempotency.finish(userId, key, status, String(body));
      else db.idempotency.release(userId, key);
    }
    return send(body);
  };
  // a client that has gone still has its answer kept: the handler answers all the same
  return false;
}
