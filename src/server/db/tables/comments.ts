/** Comments on a change request: threads, one level of replies, resolved or not. */
import type { Connection } from '../connection';
import { timestamp } from '../time';
import type { Flag } from './workspaces';

export interface CommentRow {
  id: number;
  cr_id: number;
  /** set on replies; threads are one level deep */
  parent_id: number | null;
  author_id: string;
  body: string;
  /** JSON Anchor; only on the first comment of a thread */
  anchor: string | null;
  /** the draft version the comment was written on */
  version_id: number | null;
  resolved: Flag;
  resolved_by: string | null;
  resolved_at: string | null;
  created_at: string;
}

export class Comments {
  constructor(private readonly sql: Connection) {}

  get(id: number): CommentRow | undefined {
    return this.sql.get<CommentRow>('SELECT * FROM comments WHERE id = ?', id);
  }

  /** Threads and replies, oldest first. */
  ofChangeRequest(crId: number): CommentRow[] {
    return this.sql.all<CommentRow>('SELECT * FROM comments WHERE cr_id = ? ORDER BY id', crId);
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
  }): number {
    return this.sql.run(
      'INSERT INTO comments (cr_id, parent_id, author_id, body, anchor, version_id, created_at) VALUES (?,?,?,?,?,?,?)',
      c.crId,
      c.parentId,
      c.authorId,
      c.body,
      c.anchor,
      c.versionId,
      timestamp(),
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
