/** Workspace members: who belongs to which workspace, in which role. */
import type { WorkspaceRole } from '../../../shared/api/members';
import type { Connection } from '../connection';
import { timestamp } from '../time';

export interface MemberRow {
  workspaceId: number;
  userId: string;
  role: WorkspaceRole;
  createdAt: string;
}

export class Members {
  constructor(private readonly sql: Connection) {}

  get(workspaceId: number, userId: string): MemberRow | undefined {
    return this.sql.get<MemberRow>(
      'SELECT * FROM workspace_members WHERE workspace_id = ? AND user_id = ?',
      workspaceId,
      userId,
    );
  }

  /** `userId`'s role in `workspaceId`; null when they are not a member. */
  roleOf(workspaceId: number, userId: string): WorkspaceRole | null {
    return this.get(workspaceId, userId)?.role ?? null;
  }

  /** Owners, editors, reviewers, viewers; each by name. All of them, or `limit` from `offset`. */
  inWorkspace(workspaceId: number, offset = 0, limit = -1): MemberRow[] {
    return this.sql.all<MemberRow>(
      `SELECT m.* FROM workspace_members m JOIN users u ON u.id = m.user_id WHERE m.workspace_id = ?
       ORDER BY CASE m.role WHEN 'owner' THEN 0 WHEN 'editor' THEN 1 WHEN 'reviewer' THEN 2 ELSE 3 END,
                u.name COLLATE NOCASE, u.id
       LIMIT ? OFFSET ?`,
      workspaceId,
      limit,
      offset,
    );
  }

  count(workspaceId: number): number {
    return this.sql.scalar(
      'SELECT COUNT(*) AS n FROM workspace_members WHERE workspace_id = ?',
      workspaceId,
    );
  }

  countOwners(workspaceId: number): number {
    return this.sql.scalar(
      "SELECT COUNT(*) AS n FROM workspace_members WHERE workspace_id = ? AND role = 'owner'",
      workspaceId,
    );
  }

  /** How many workspaces `userId` is a member of. */
  countOf(userId: string): number {
    return this.sql.scalar('SELECT COUNT(*) AS n FROM workspace_members WHERE user_id = ?', userId);
  }

  /** Whether they were a member. */
  remove(workspaceId: number, userId: string): boolean {
    return (
      this.sql.run(
        'DELETE FROM workspace_members WHERE workspace_id = ? AND user_id = ?',
        workspaceId,
        userId,
      ).changes > 0
    );
  }

  /** Add a member, or change the role of one. */
  put(workspaceId: number, userId: string, role: WorkspaceRole): void {
    this.sql.run(
      `INSERT INTO workspace_members (workspace_id, user_id, role, created_at) VALUES (?,?,?,?)
       ON CONFLICT (workspace_id, user_id) DO UPDATE SET role = excluded.role`,
      workspaceId,
      userId,
      role,
      timestamp(),
    );
  }
}
