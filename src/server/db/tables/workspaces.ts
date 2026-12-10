/** Workspaces: a set of files and the rules for merging into them. */
import type { WorkspaceRole } from '../../../shared/api/members';
import type { Connection } from '../connection';
import { FlagReader } from '../flags';
import { timestamp } from '../time';

export interface WorkspaceRow {
  id: number;
  name: string;
  description: string;
  requiredApprovals: number;
  requireChecks: boolean;
  dismissStaleApprovals: boolean;
  /** a move of more than this many basis points in a percentage key output needs `impact_approver` */
  impactBps: number | null;
  impactApprover: string | null;
  /** only owners may merge, not editors (D8) */
  onlyOwnersMerge: boolean;
  createdAt: string;
}

export type WorkspaceRules = Pick<
  WorkspaceRow,
  | 'requiredApprovals'
  | 'requireChecks'
  | 'dismissStaleApprovals'
  | 'impactBps'
  | 'impactApprover'
  | 'onlyOwnersMerge'
>;

export class Workspaces {
  private readonly rows: FlagReader<
    WorkspaceRow,
    'requireChecks' | 'dismissStaleApprovals' | 'onlyOwnersMerge'
  >;

  constructor(private readonly sql: Connection) {
    this.rows = new FlagReader(sql, ['requireChecks', 'dismissStaleApprovals', 'onlyOwnersMerge']);
  }

  get(id: number): WorkspaceRow | undefined {
    return this.rows.get('SELECT * FROM workspaces WHERE id = ?', id);
  }

  all(): WorkspaceRow[] {
    return this.rows.all('SELECT * FROM workspaces ORDER BY id');
  }

  /** The workspaces `userId` is a member of, with their role there, oldest first. */
  /** A page of the workspaces someone is a member of, oldest first: `limit` after `after`. */
  pageOfMember(
    userId: string,
    after: number,
    limit: number,
  ): Array<WorkspaceRow & { role: WorkspaceRole }> {
    return this.rows.all(
      `SELECT w.*, m.role FROM workspace_members m JOIN workspaces w ON w.id = m.workspace_id
       WHERE m.user_id = ? AND m.workspace_id > ? ORDER BY m.workspace_id LIMIT ?`,
      userId,
      after,
      limit,
    ) as Array<WorkspaceRow & { role: WorkspaceRole }>;
  }

  ofMember(userId: string): Array<WorkspaceRow & { role: WorkspaceRole }> {
    return this.rows.all(
      `SELECT w.*, m.role FROM workspaces w JOIN workspace_members m ON m.workspace_id = w.id
       WHERE m.user_id = ? ORDER BY w.id`,
      userId,
    ) as Array<WorkspaceRow & { role: WorkspaceRole }>;
  }

  insert(w: {
    name: string;
    description: string;
    requiredApprovals: number;
    requireChecks: boolean;
  }): number {
    return this.sql.run(
      'INSERT INTO workspaces (name, description, required_approvals, require_checks, created_at) VALUES (?,?,?,?,?)',
      w.name,
      w.description,
      w.requiredApprovals,
      w.requireChecks ? 1 : 0,
      timestamp(),
    ).id;
  }

  setRules(id: number, rules: WorkspaceRules): void {
    this.sql.run(
      'UPDATE workspaces SET required_approvals = ?, require_checks = ?, dismiss_stale_approvals = ?, impact_bps = ?, impact_approver = ?, only_owners_merge = ? WHERE id = ?',
      rules.requiredApprovals,
      rules.requireChecks ? 1 : 0,
      rules.dismissStaleApprovals ? 1 : 0,
      rules.impactBps,
      rules.impactApprover,
      rules.onlyOwnersMerge ? 1 : 0,
      id,
    );
  }
}
