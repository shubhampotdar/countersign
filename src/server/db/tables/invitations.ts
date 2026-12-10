/** Invitations to a workspace, by email address, found by the hash of their token. */
import type { WorkspaceRole } from '../../../shared/api/members';
import type { Connection } from '../connection';
import { timestamp } from '../time';

export interface InvitationRow {
  id: number;
  workspaceId: number;
  email: string;
  role: WorkspaceRole;
  tokenHash: string;
  invitedBy: string;
  createdAt: string;
  expiresAt: string;
}

export class Invitations {
  constructor(private readonly sql: Connection) {}

  get(id: number): InvitationRow | undefined {
    return this.sql.get<InvitationRow>('SELECT * FROM invitations WHERE id = ?', id);
  }

  byTokenHash(hash: string): InvitationRow | undefined {
    return this.sql.get<InvitationRow>('SELECT * FROM invitations WHERE token_hash = ?', hash);
  }

  /** Newest first: `limit` from `offset`. */
  ofWorkspace(workspaceId: number, offset: number, limit: number): InvitationRow[] {
    return this.sql.all<InvitationRow>(
      'SELECT * FROM invitations WHERE workspace_id = ? ORDER BY id DESC LIMIT ? OFFSET ?',
      workspaceId,
      limit,
      offset,
    );
  }

  /** An address invited again replaces its earlier invitation to the workspace. */
  replace(i: Omit<InvitationRow, 'id' | 'createdAt'>): number {
    return this.sql.tx(() => {
      this.sql.run(
        'DELETE FROM invitations WHERE workspace_id = ? AND email = ?',
        i.workspaceId,
        i.email,
      );
      return this.sql.run(
        'INSERT INTO invitations (workspace_id, email, role, token_hash, invited_by, created_at, expires_at) VALUES (?,?,?,?,?,?,?)',
        i.workspaceId,
        i.email,
        i.role,
        i.tokenHash,
        i.invitedBy,
        timestamp(),
        i.expiresAt,
      ).id;
    });
  }

  delete(id: number): void {
    this.sql.run('DELETE FROM invitations WHERE id = ?', id);
  }
}
