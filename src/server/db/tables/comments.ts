/** Comments on a change request: threads, one level of replies, resolved or not. */
import type { Connection } from '../connection';
import { FlagReader } from '../flags';
import { timestamp } from '../time';

export interface CommentRow {
  id: number;
  crId: number;
  /** set on replies; threads are one level deep */
  parentId: number | null;
  authorId: string;
  body: string;
  /** JSON Anchor; only on the first comment of a thread */
  anchor: string | null;
  /** the draft version the comment was written on */
  versionId: number | null;
  resolved: boolean;
  resolvedBy: string | null;
  resolvedAt: string | null;
  createdAt: string;
  /** JSON string[]: the people its mentions notified */
  mentions: string;
}

export class Comments {
  private readonly rows: FlagReader<CommentRow, 'resolved'>;

  constructor(private readonly sql: Connection) {
    this.rows = new FlagReader(sql, ['resolved']);
  }

  get(id: number): CommentRow | undefined {
    return this.rows.get('SELECT * FROM comments WHERE id = ?', id);
  }

  /** Threads and replies, oldest first. */
  ofChangeRequest(crId: number): CommentRow[] {
    return this.rows.all('SELECT * FROM comments WHERE cr_id = ? ORDER BY id', crId);
  }

  /** A page of a change request's threads (first comments), newest first: `limit` below `below`. */
  threadPage(crId: number, below: number, limit: number): CommentRow[] {
    return this.rows.all(
      'SELECT * FROM comments WHERE cr_id = ? AND parent_id IS NULL AND id < ? ORDER BY id DESC LIMIT ?',
      crId,
      below,
      limit,
    );
  }

  /** A page of a thread's replies, oldest first. */
  replyPage(threadId: number, after: number, limit: number): CommentRow[] {
    return this.rows.all(
      'SELECT * FROM comments WHERE parent_id = ? AND id > ? ORDER BY id LIMIT ?',
      threadId,
      after,
      limit,
    );
  }

  /** Who has written in a thread, its first comment included. */
  writersOf(threadId: number): string[] {
    return this.sql
      .all<{ authorId: string }>(
        'SELECT DISTINCT author_id FROM comments WHERE id = ? OR parent_id = ?',
        threadId,
        threadId,
      )
      .map((r) => r.authorId);
  }

  /** How many threads a change request has, and how many of them are resolved. */
  threadCounts(crId: number): { threads: number; resolved: number } {
    const row = this.sql.get<{ threads: number; resolved: number | null }>(
      'SELECT COUNT(*) AS threads, SUM(resolved) AS resolved FROM comments WHERE cr_id = ? AND parent_id IS NULL',
      crId,
    );
    return { threads: row?.threads ?? 0, resolved: row?.resolved ?? 0 };
  }

  count(crId: number): number {
    return this.sql.scalar('SELECT COUNT(*) AS n FROM comments WHERE cr_id = ?', crId);
  }

  insert(c: {
    crId: number;
    parentId: number | null;
    authorId: string;
    body: string;
    anchor: string | null;
    versionId: number;
    mentions?: string[];
  }): number {
    return this.sql.run(
      'INSERT INTO comments (cr_id, parent_id, author_id, body, anchor, version_id, created_at, mentions) VALUES (?,?,?,?,?,?,?,?)',
      c.crId,
      c.parentId,
      c.authorId,
      c.body,
      c.anchor,
      c.versionId,
      timestamp(),
      JSON.stringify(c.mentions ?? []),
    ).id;
  }

  /** Resolve a thread (`by` someone), or reopen it (`by` null). */
  setResolved(threadId: number, by: string | null): void {
    this.sql.run(
      'UPDATE comments SET resolved = ?, resolved_by = ?, resolved_at = ? WHERE id = ?',
      by ? 1 : 0,
      by,
      by ? timestamp() : null,
      threadId,
    );
  }
}
