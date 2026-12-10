/**
 * The answers kept for an `Idempotency-Key` (api/idempotency.ts): one row
 * per person and key, from the first request with it until it expires.
 * Kept: the route and a hash of the request, whether it is still running,
 * and its answer once it succeeded (ids and records, never a file's bytes).
 */
import type { Connection } from '../connection';

/** What a request finds for its key. */
export type KeyState =
  | { state: 'new' }
  | { state: 'running' }
  | { state: 'other-request' }
  | { state: 'done'; status: number; body: string };

export class IdempotencyKeys {
  constructor(private readonly sql: Connection) {}

  /** Claim `key` for this request, or say what a request before it left. */
  begin(
    userId: string,
    key: string,
    requestHash: string,
    now: number,
    expiresAt: number,
  ): KeyState {
    // an expired key is as good as new
    this.sql.run(
      'DELETE FROM idempotency_keys WHERE user_id = ? AND key = ? AND expires_at <= ?',
      userId,
      key,
      now,
    );
    const claimed = this.sql.run(
      `INSERT INTO idempotency_keys (user_id, key, request_hash, status, created_at, expires_at)
       VALUES (?, ?, ?, 'running', ?, ?) ON CONFLICT DO NOTHING`,
      userId,
      key,
      requestHash,
      now,
      expiresAt,
    ).changes;
    if (claimed) return { state: 'new' };
    const row = this.sql.get<{
      requestHash: string;
      status: string;
      responseStatus: number | null;
      responseBody: string | null;
    }>(
      `SELECT request_hash AS requestHash, status, response_status AS responseStatus,
              response_body AS responseBody
       FROM idempotency_keys WHERE user_id = ? AND key = ?`,
      userId,
      key,
    );
    if (!row) return { state: 'new' };
    if (row.requestHash !== requestHash) return { state: 'other-request' };
    if (row.status === 'running' || row.responseStatus === null || row.responseBody === null)
      return { state: 'running' };
    return { state: 'done', status: row.responseStatus, body: row.responseBody };
  }

  /** Keep the answer the request got. */
  finish(userId: string, key: string, status: number, body: string): void {
    this.sql.run(
      `UPDATE idempotency_keys SET status = 'done', response_status = ?, response_body = ?
       WHERE user_id = ? AND key = ?`,
      status,
      body,
      userId,
      key,
    );
  }

  /** Let the key go: the request changed nothing, and asking again runs it again. */
  release(userId: string, key: string): void {
    this.sql.run('DELETE FROM idempotency_keys WHERE user_id = ? AND key = ?', userId, key);
  }

  /** Forget expired keys; how many. */
  prune(now: number): number {
    return this.sql.run('DELETE FROM idempotency_keys WHERE expires_at <= ?', now).changes;
  }
}
