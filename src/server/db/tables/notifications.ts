/** Notifications (D18): one row per person per thing that happened, and which kinds each person also gets by email. */
import type { Connection } from '../connection';
import { timestamp } from '../time';

export interface NotificationRow {
  id: number;
  userId: string;
  type: string;
  workspaceId: number;
  crId: number | null;
  commentId: number | null;
  actorId: string | null;
  text: string;
  createdAt: string;
  readAt: string | null;
}

/**
 * A notification is shown only while its person is a member of its
 * workspace: one from a workspace they have left is never listed, counted or
 * changed.
 */
const STILL_MEMBER = `EXISTS (SELECT 1 FROM workspace_members m
  WHERE m.workspace_id = n.workspace_id AND m.user_id = n.user_id)`;

export class Notifications {
  constructor(private readonly sql: Connection) {}

  insert(n: Omit<NotificationRow, 'id' | 'createdAt' | 'readAt'>): number {
    return this.sql.run(
      `INSERT INTO notifications (user_id, type, workspace_id, cr_id, comment_id, actor_id, text, created_at)
       VALUES (?,?,?,?,?,?,?,?)`,
      n.userId,
      n.type,
      n.workspaceId,
      n.crId,
      n.commentId,
      n.actorId,
      n.text,
      timestamp(),
    ).id;
  }

  get(userId: string, id: number): NotificationRow | undefined {
    return this.sql.get<NotificationRow>(
      `SELECT n.* FROM notifications n WHERE n.id = ? AND n.user_id = ? AND ${STILL_MEMBER}`,
      id,
      userId,
    );
  }

  /** A page of someone's notifications, newest first: `limit` below `below`. */
  page(userId: string, below: number, limit: number, unreadOnly: boolean): NotificationRow[] {
    return this.sql.all<NotificationRow>(
      `SELECT n.* FROM notifications n
       WHERE n.user_id = ? AND n.id < ? ${unreadOnly ? 'AND n.read_at IS NULL' : ''} AND ${STILL_MEMBER}
       ORDER BY n.id DESC LIMIT ?`,
      userId,
      below,
      limit,
    );
  }

  /** Unread, counted up to `cap`: the bell shows "99+" past it. */
  countUnread(userId: string, cap: number): number {
    return this.sql.scalar(
      `SELECT COUNT(*) AS n FROM (SELECT 1 FROM notifications n
         WHERE n.user_id = ? AND n.read_at IS NULL AND ${STILL_MEMBER} LIMIT ?)`,
      userId,
      cap,
    );
  }

  setRead(userId: string, id: number, read: boolean): void {
    this.sql.run(
      'UPDATE notifications SET read_at = ? WHERE id = ? AND user_id = ?',
      read ? timestamp() : null,
      id,
      userId,
    );
  }

  markAllRead(userId: string): number {
    return this.sql.run(
      `UPDATE notifications AS n SET read_at = ? WHERE n.user_id = ? AND n.read_at IS NULL AND ${STILL_MEMBER}`,
      timestamp(),
      userId,
    ).changes;
  }

  /** Forget notifications older than `before`. */
  prune(before: string): number {
    return this.sql.run('DELETE FROM notifications WHERE created_at < ?', before).changes;
  }

  /** The kinds whose email setting someone has changed from the default. */
  preferences(userId: string): Map<string, boolean> {
    const rows = this.sql.all<{ type: string; email: number }>(
      'SELECT type, email FROM notification_preferences WHERE user_id = ?',
      userId,
    );
    return new Map(rows.map((r) => [r.type, r.email === 1]));
  }

  setPreference(userId: string, type: string, email: boolean): void {
    this.sql.run(
      `INSERT INTO notification_preferences (user_id, type, email) VALUES (?,?,?)
       ON CONFLICT (user_id, type) DO UPDATE SET email = excluded.email`,
      userId,
      type,
      email ? 1 : 0,
    );
  }
}
