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
 * The answer is kept in the transaction that writes (route.ts, `settle`), so
 * there is never a write without its kept answer, nor a kept answer without
 * its write. Anything else lets the key go, in a `finally`: a refusal, which
 * changes nothing (and may quote the file, as a merge's blockers do), and a
 * failure before the commit. Asked again, such a request runs again, as
 * things are then. Keys are kept for IDEMPOTENCY_HOURS, per person.
 *
 * A claim names the process start that made it: one left `running` by a
 * process that has stopped never committed (its answer would have been kept
 * with the write), so it is let go when it is met, and at start-up.
 */
import { createHash } from 'node:crypto';
import type { Request, Response } from 'express';
import {
  IDEMPOTENCY_HEADER,
  IDEMPOTENCY_HOURS,
  IDEMPOTENCY_KEY,
  IDEMPOTENCY_KEY_SHAPE,
} from '../../shared/api/common';
import type { Db } from '../db';
import { HttpError } from '../errors';

const HOUR_MS = 60 * 60 * 1000;
const KEY_SHAPE = IDEMPOTENCY_KEY_SHAPE;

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
 * write keeps its answer, and the route lets the key go on every other path.
 */
export interface KeyClaim {
  userId: string;
  key: string;
  hash: string;
  now: number;
}

export function claimKey(db: Db, res: Response, claim: KeyClaim): boolean {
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
  return false;
}

/**
 * Keep the answer to a claimed request, in the transaction that writes: kept
 * even if the claim went meanwhile, so what was written always has its answer.
 */
export function keepAnswer(
  db: Db,
  claim: KeyClaim,
  workspaceId: number | null,
  status: number,
  body: string,
): void {
  db.idempotency.finish(
    { ...claim, expiresAt: claim.now + IDEMPOTENCY_HOURS * HOUR_MS, workspaceId },
    status,
    body,
  );
}
