/**
 * Returned copies placed against a file and waiting to become a draft. The
 * token handed out is random and only its hash is kept; it works for the
 * person who placed the copy, on that file, once, until it expires. Until
 * then the copy's stored file counts as used, so collection keeps it.
 */
import { createHash } from 'node:crypto';
import type { Connection } from '../connection';

export interface PlacedCopyRow {
  userId: string;
  fileId: number;
  blob: string;
  /** the newest version of the draft the copy matched, when it was placed into an active one */
  draftHeadId: number | null;
}

/** How long a used token still holds its file: the draft version is written by then. */
const HOLD_AFTER_USE_MS = 60 * 60 * 1000;

export class PlacedCopies {
  constructor(private readonly sql: Connection) {}

  add(tokenHash: string, copy: PlacedCopyRow, expiresAt: number): void {
    this.sql.run(
      `INSERT INTO placed_copies (token_hash, user_id, file_id, blob, draft_head_id, expires_at)
       VALUES (?, ?, ?, ?, ?, ?)`,
      tokenHash,
      copy.userId,
      copy.fileId,
      copy.blob,
      copy.draftHeadId,
      expiresAt,
    );
  }

  /**
   * Use a token, once: the copy it names, if it is this person's on this
   * file, unused and unexpired; otherwise undefined, whatever the reason.
   */
  use(
    tokenHash: string,
    userId: string,
    fileId: number,
    now: number,
  ): Pick<PlacedCopyRow, 'blob' | 'draftHeadId'> | undefined {
    return this.sql.get<Pick<PlacedCopyRow, 'blob' | 'draftHeadId'>>(
      `UPDATE placed_copies SET used_at = ?, expires_at = MAX(expires_at, ?)
       WHERE token_hash = ? AND user_id = ? AND file_id = ? AND used_at IS NULL AND expires_at > ?
       RETURNING blob, draft_head_id AS draftHeadId`,
      now,
      now + HOLD_AFTER_USE_MS,
      tokenHash,
      userId,
      fileId,
      now,
    );
  }

  /** What a token would give, without using it: the write that uses it does that (`use`). */
  peek(
    tokenHash: string,
    userId: string,
    fileId: number,
    now: number,
  ): Pick<PlacedCopyRow, 'blob' | 'draftHeadId'> | undefined {
    return this.sql.get<Pick<PlacedCopyRow, 'blob' | 'draftHeadId'>>(
      `SELECT blob, draft_head_id AS draftHeadId FROM placed_copies
       WHERE token_hash = ? AND user_id = ? AND file_id = ? AND used_at IS NULL AND expires_at > ?`,
      tokenHash,
      userId,
      fileId,
      now,
    );
  }

  /** Whether a copy still waiting (or just used) holds this file. */
  holds(blob: string, now: number): boolean {
    return (
      this.sql.get(
        'SELECT 1 AS held FROM placed_copies WHERE blob = ? AND expires_at > ? LIMIT 1',
        blob,
        now,
      ) !== undefined
    );
  }

  /** Forget expired copies. */
  prune(now: number): number {
    return this.sql.run('DELETE FROM placed_copies WHERE expires_at <= ?', now).changes;
  }

  /** For tests: the file a token names. */
  blobOf(token: string): string | undefined {
    return this.sql.get<{ blob: string }>(
      'SELECT blob FROM placed_copies WHERE token_hash = ?',
      hashToken(token),
    )?.blob;
  }

  /** For tests: make every copy expire at `at`. */
  expireAll(at: number): void {
    this.sql.run('UPDATE placed_copies SET expires_at = ?', at);
  }
}

/** Only a token's hash is stored. */
export function hashToken(token: string): string {
  return createHash('sha256').update(token, 'utf8').digest('hex');
}
