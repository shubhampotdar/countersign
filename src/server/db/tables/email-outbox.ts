/** Email waiting to be sent (D18), so a restart or a slow mail server loses nothing. */
import type { Connection } from '../connection';
import { timestamp } from '../time';

export interface EmailRow {
  id: number;
  toAddress: string;
  subject: string;
  text: string;
  status: 'pending' | 'sent' | 'failed';
  attempts: number;
  nextAttemptAt: string | null;
  createdAt: string;
  sentAt: string | null;
}

export class EmailOutbox {
  constructor(private readonly sql: Connection) {}

  add(e: { to: string; subject: string; text: string }): number {
    const now = timestamp();
    return this.sql.run(
      'INSERT INTO email_outbox (to_address, subject, text, next_attempt_at, created_at) VALUES (?,?,?,?,?)',
      e.to,
      e.subject,
      e.text,
      now,
      now,
    ).id;
  }

  /** Pending email whose time has come, oldest first. */
  due(now: string, limit: number): EmailRow[] {
    return this.sql.all<EmailRow>(
      `SELECT * FROM email_outbox WHERE status = 'pending' AND next_attempt_at <= ?
       ORDER BY next_attempt_at LIMIT ?`,
      now,
      limit,
    );
  }

  sent(id: number): void {
    this.sql.run(
      "UPDATE email_outbox SET status = 'sent', attempts = attempts + 1, sent_at = ?, next_attempt_at = NULL WHERE id = ?",
      timestamp(),
      id,
    );
  }

  /** A failed try: again at `next`, or given up when `next` is null. */
  failed(id: number, next: string | null): void {
    this.sql.run(
      `UPDATE email_outbox SET attempts = attempts + 1, next_attempt_at = ?,
         status = CASE WHEN ? IS NULL THEN 'failed' ELSE 'pending' END WHERE id = ?`,
      next,
      next,
      id,
    );
  }

  /** How many emails to `address` were queued at or after `since`. */
  countTo(address: string, since: string): number {
    return (
      this.sql.get<{ n: number }>(
        'SELECT COUNT(*) AS n FROM email_outbox WHERE created_at >= ? AND to_address = ?',
        since,
        address,
      )?.n ?? 0
    );
  }

  all(): EmailRow[] {
    return this.sql.all<EmailRow>('SELECT * FROM email_outbox ORDER BY id');
  }

  /** Forget email created before `before` that is no longer waiting. */
  prune(before: string): number {
    return this.sql.run(
      "DELETE FROM email_outbox WHERE created_at < ? AND status != 'pending'",
      before,
    ).changes;
  }
}
