/** Personal API tokens: their name, scope and expiry, and the hash of their secret. */
import type { TokenScope } from '../../../shared/api/tokens';
import type { Connection } from '../connection';
import { timestamp } from '../time';

export interface ApiTokenRow {
  id: number;
  userId: string;
  name: string;
  scope: TokenScope;
  secretHash: string;
  createdAt: string;
  expiresAt: string | null;
  lastUsedAt: string | null;
}

export class ApiTokens {
  constructor(private readonly sql: Connection) {}

  get(id: number): ApiTokenRow | undefined {
    return this.sql.get<ApiTokenRow>('SELECT * FROM api_tokens WHERE id = ?', id);
  }

  /** Newest first. */
  ofUser(userId: string): ApiTokenRow[] {
    return this.sql.all<ApiTokenRow>(
      'SELECT * FROM api_tokens WHERE user_id = ? ORDER BY id DESC',
      userId,
    );
  }

  /** Returns the new token's id, which its full form names: `csk_<id>_<secret>`. */
  insert(t: {
    userId: string;
    name: string;
    scope: TokenScope;
    expiresAt: string | null;
    secretHash: string;
  }): number {
    return this.sql.run(
      'INSERT INTO api_tokens (user_id, name, scope, secret_hash, created_at, expires_at) VALUES (?,?,?,?,?,?)',
      t.userId,
      t.name,
      t.scope,
      t.secretHash,
      timestamp(),
      t.expiresAt,
    ).id;
  }

  touch(id: number): void {
    this.sql.run('UPDATE api_tokens SET last_used_at = ? WHERE id = ?', timestamp(), id);
  }

  /** Every token of a person. Returns how many ended. */
  deleteAllOf(userId: string): number {
    return this.sql.run('DELETE FROM api_tokens WHERE user_id = ?', userId).changes;
  }

  /** Every token of anyone without a password (see Sessions.deleteOfPasswordless). */
  deleteOfPasswordless(): number {
    return this.sql.run(
      'DELETE FROM api_tokens WHERE user_id IN (SELECT id FROM users WHERE password_hash IS NULL)',
    ).changes;
  }

  /** Returns whether this person had such a token. */
  delete(id: number, userId: string): boolean {
    return (
      this.sql.run('DELETE FROM api_tokens WHERE id = ? AND user_id = ?', id, userId).changes > 0
    );
  }
}
