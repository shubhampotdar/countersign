/** Who is asked to review every change request opened on a file (D21). */
import type { Connection } from '../connection';

export class DefaultReviewers {
  constructor(private readonly sql: Connection) {}

  of(fileId: number): string[] {
    return this.sql
      .all<{ userId: string }>(
        'SELECT user_id FROM file_default_reviewers WHERE file_id = ? ORDER BY user_id',
        fileId,
      )
      .map((r) => r.userId);
  }

  set(fileId: number, userIds: readonly string[]): void {
    this.sql.run('DELETE FROM file_default_reviewers WHERE file_id = ?', fileId);
    for (const userId of new Set(userIds))
      this.sql.run(
        'INSERT INTO file_default_reviewers (file_id, user_id) VALUES (?, ?)',
        fileId,
        userId,
      );
  }

  /** Someone who left a workspace is no longer asked by default on its files. */
  removeFromWorkspace(workspaceId: number, userId: string): void {
    this.sql.run(
      `DELETE FROM file_default_reviewers WHERE user_id = ?
         AND file_id IN (SELECT id FROM files WHERE workspace_id = ?)`,
      userId,
      workspaceId,
    );
  }
}
