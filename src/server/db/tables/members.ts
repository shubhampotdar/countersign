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
