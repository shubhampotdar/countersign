/**
 * The answers kept for an `Idempotency-Key` (api/idempotency.ts): one row
 * per person and key, from the first request with it until it expires.
 * Kept: the route and a hash of the request, whether it is still running,
 * and its answer once it succeeded (ids and records, never a file's bytes).
 */
import { randomUUID } from 'node:crypto';
import type { Connection } from '../connection';

/** This process's start: a claim made by another start was left by a process that stopped. */
export const PROCESS_START = randomUUID();

/** What a request finds for its key. */
export type KeyState =
  | { state: 'new' }
  | { state: 'running' }
  | { state: 'other-request' }
  | { state: 'done'; status: number; body: string };

export class IdempotencyKeys {
  constructor(
    private readonly sql: Connection,
    /** whose claims are live; another start's `running` claim never committed */
    private readonly start: string = PROCESS_START,
  ) {}

  /** Claim `key` for this request, or say what a request before it left. */
  begin(
    userId: string,
    key: string,
    requestHash: string,
    now: number,
    expiresAt: number,
  ): KeyState {
    // an expired key is as good as new, and so is a claim a stopped process left
    this.sql.run(
      `DELETE FROM idempotency_keys WHERE user_id = ? AND key = ?
         AND (expires_at <= ? OR (status = 'running' AND claimed_by <> ?))`,
      userId,
      key,
      now,
      this.start,
    );
    const claimed = this.sql.run(
      `INSERT INTO idempotency_keys
         (user_id, key, request_hash, status, created_at, expires_at, claimed_by)
       VALUES (?, ?, ?, 'running', ?, ?, ?) ON CONFLICT DO NOTHING`,
      userId,
      key,
      requestHash,
      now,
      expiresAt,
      this.start,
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

  /**
   * What became of a person's key, for a client whose answer was lost. A
   * claim left by a process that stopped committed nothing, so it is none.
   */
  outcome(
    userId: string,
    key: string,
    now: number,
  ):
    | { state: 'none' }
    | { state: 'running' }
    | { state: 'done'; status: number; body: string; workspaceId: number | null } {
    const row = this.sql.get<{
      status: string;
      claimedBy: string;
      responseStatus: number | null;
      responseBody: string | null;
      workspaceId: number | null;
    }>(
      `SELECT status, claimed_by AS claimedBy, response_status AS responseStatus,
              response_body AS responseBody, workspace_id AS workspaceId
       FROM idempotency_keys WHERE user_id = ? AND key = ? AND expires_at > ?`,
      userId,
      key,
      now,
    );
    if (!row) return { state: 'none' };
    if (row.status === 'done' && row.responseStatus !== null && row.responseBody !== null)
      return {
        state: 'done',
        status: row.responseStatus,
        body: row.responseBody,
        workspaceId: row.workspaceId,
      };
    return row.claimedBy === this.start ? { state: 'running' } : { state: 'none' };
  }

  /**
   * Keep the answer the request got: in the transaction that writes it
   * (route.ts). Kept whether or not its claim is still there, so a write that
   * commits always has its answer.
   */
  finish(
    claim: {
      userId: string;
      key: string;
      hash: string;
      now: number;
      expiresAt: number;
      /** the workspace the write was made in, if any */
      workspaceId: number | null;
    },
    status: number,
    body: string,
  ): void {
    const { userId, key, hash, now, expiresAt, workspaceId } = claim;
    this.sql.run(
      `INSERT INTO idempotency_keys
         (user_id, key, request_hash, status, created_at, expires_at, claimed_by,
          response_status, response_body, workspace_id)
       VALUES (?, ?, ?, 'done', ?, ?, ?, ?, ?, ?)
       ON CONFLICT (user_id, key) DO UPDATE SET
         request_hash = excluded.request_hash, status = 'done',
         response_status = excluded.response_status, response_body = excluded.response_body,
         workspace_id = excluded.workspace_id`,
      userId,
      key,
      hash,
      now,
      expiresAt,
      this.start,
      status,
      body,
      workspaceId,
    );
  }

  /**
   * Let the claim go: the request committed nothing, so asking again runs it
   * again. A kept answer stays: it went with a write.
   */
  release(userId: string, key: string): void {
    this.sql.run(
      "DELETE FROM idempotency_keys WHERE user_id = ? AND key = ? AND status = 'running'",
      userId,
      key,
    );
  }

  /** At start-up: every claim still `running` was left by a process that stopped; how many. */
  releaseAbandoned(): number {
    return this.sql.run(
      "DELETE FROM idempotency_keys WHERE status = 'running' AND claimed_by <> ?",
      this.start,
    ).changes;
  }

  /** Forget expired keys; how many. */
  prune(now: number): number {
    return this.sql.run('DELETE FROM idempotency_keys WHERE expires_at <= ?', now).changes;
  }
}
