/** Password resets: a one-time link to set a new password, found by the hash of its token. */
import type { Connection } from '../connection';
import { timestamp } from '../time';

export interface PasswordResetRow {
  id: number;
  userId: string;
  tokenHash: string;
  createdAt: string;
  expiresAt: string;
}

export class PasswordResets {
  constructor(private readonly sql: Connection) {}

  byTokenHash(hash: string): PasswordResetRow | undefined {
    return this.sql.get<PasswordResetRow>(
      'SELECT * FROM password_resets WHERE token_hash = ?',
      hash,
    );
  }

  insert(r: { userId: string; tokenHash: string; expiresAt: string }): void {
    this.sql.run(
      'INSERT INTO password_resets (user_id, token_hash, created_at, expires_at) VALUES (?,?,?,?)',
      r.userId,
      r.tokenHash,
      timestamp(),
      r.expiresAt,
    );
  }

  /** Every reset of a person: one is used, so none of the others may be. */
  deleteAllOf(userId: string): void {
    this.sql.run('DELETE FROM password_resets WHERE user_id = ?', userId);
  }

  deleteExpired(now: string): number {
    return this.sql.run('DELETE FROM password_resets WHERE expires_at <= ?', now).changes;
  }
}
