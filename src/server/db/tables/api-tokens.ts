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

  /**
   * The token's row is made before its secret's hash is known, since the
   * token names its row: `csk_<id>_<secret>`. Both happen in one transaction.
   */
  insert(t: {
    userId: string;
    name: string;
    scope: TokenScope;
    expiresAt: string | null;
    secretHash: (id: number) => string;
  }): number {
    return this.sql.tx(() => {
      const id = this.sql.run(
        "INSERT INTO api_tokens (user_id, name, scope, secret_hash, created_at, expires_at) VALUES (?,?,?,'',?,?)",
        t.userId,
        t.name,
        t.scope,
        timestamp(),
        t.expiresAt,
      ).id;
      this.sql.run('UPDATE api_tokens SET secret_hash = ? WHERE id = ?', t.secretHash(id), id);
      return id;
    });
  }

  touch(id: number): void {
    this.sql.run('UPDATE api_tokens SET last_used_at = ? WHERE id = ?', timestamp(), id);
  }

  /** Returns whether this person had such a token. */
  delete(id: number, userId: string): boolean {
    return (
      this.sql.run('DELETE FROM api_tokens WHERE id = ? AND user_id = ?', id, userId).changes > 0
    );
  }
}
