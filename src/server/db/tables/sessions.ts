/** Sessions: one per browser a person is signed in to, found by the hash of its cookie. */
import type { Connection } from '../connection';
import { timestamp } from '../time';

export interface SessionRow {
  id: number;
  userId: string;
  tokenHash: string;
  createdAt: string;
  lastSeenAt: string;
  device: string;
  address: string;
}

export class Sessions {
  constructor(private readonly sql: Connection) {}

  byTokenHash(hash: string): SessionRow | undefined {
    return this.sql.get<SessionRow>('SELECT * FROM sessions WHERE token_hash = ?', hash);
  }

  /** Whether this session of this person still exists. */
  held(id: number, userId: string): boolean {
    return (
      this.sql.get('SELECT 1 FROM sessions WHERE id = ? AND user_id = ?', id, userId) !== undefined
    );
  }

  /** Most recently used first. */
  ofUser(userId: string): SessionRow[] {
    return this.sql.all<SessionRow>(
      'SELECT * FROM sessions WHERE user_id = ? ORDER BY last_seen_at DESC, id DESC',
      userId,
    );
  }

  insert(s: { userId: string; tokenHash: string; device: string; address: string }): number {
    const now = timestamp();
    return this.sql.run(
      'INSERT INTO sessions (user_id, token_hash, created_at, last_seen_at, device, address) VALUES (?,?,?,?,?,?)',
      s.userId,
      s.tokenHash,
      now,
      now,
      s.device,
      s.address,
    ).id;
  }

  touch(id: number, seen: { device: string; address: string }): void {
    this.sql.run(
      'UPDATE sessions SET last_seen_at = ?, device = ?, address = ? WHERE id = ?',
      timestamp(),
      seen.device,
      seen.address,
      id,
    );
  }

  /** Returns whether there was such a session of this person. */
  delete(id: number, userId: string): boolean {
    return (
      this.sql.run('DELETE FROM sessions WHERE id = ? AND user_id = ?', id, userId).changes > 0
    );
  }

  /** Every session of a person but `keep` (null: every one). Returns how many ended. */
  deleteAllOf(userId: string, keep: number | null): number {
    return this.sql.run('DELETE FROM sessions WHERE user_id = ? AND id IS NOT ?', userId, keep)
      .changes;
  }

  /**
   * Every session of anyone without a password, who cannot have signed in
   * with one: a session left from demo mode, or a sign-in before a reset that
   * cleared it. Returns how many ended.
   */
  deleteOfPasswordless(): number {
    return this.sql.run(
      'DELETE FROM sessions WHERE user_id IN (SELECT id FROM users WHERE password_hash IS NULL)',
    ).changes;
  }

  /** Sessions unused since `idleBefore`, or started before `startedBefore`. */
  deleteExpired(idleBefore: string, startedBefore: string): number {
    return this.sql.run(
      'DELETE FROM sessions WHERE last_seen_at < ? OR created_at < ?',
      idleBefore,
      startedBefore,
    ).changes;
  }
}
