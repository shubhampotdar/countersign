/** Workspaces: a set of files and the rules for merging into them. */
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
  createdAt: string;
}

export type WorkspaceRules = Pick<
  WorkspaceRow,
  'requiredApprovals' | 'requireChecks' | 'dismissStaleApprovals' | 'impactBps' | 'impactApprover'
>;

export class Workspaces {
  private readonly rows: FlagReader<WorkspaceRow, 'requireChecks' | 'dismissStaleApprovals'>;

  constructor(private readonly sql: Connection) {
    this.rows = new FlagReader(sql, ['requireChecks', 'dismissStaleApprovals']);
  }

  get(id: number): WorkspaceRow | undefined {
    return this.rows.get('SELECT * FROM workspaces WHERE id = ?', id);
  }

  all(): WorkspaceRow[] {
    return this.rows.all('SELECT * FROM workspaces ORDER BY id');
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
      'UPDATE workspaces SET required_approvals = ?, require_checks = ?, dismiss_stale_approvals = ?, impact_bps = ?, impact_approver = ? WHERE id = ?',
      rules.requiredApprovals,
      rules.requireChecks ? 1 : 0,
      rules.dismissStaleApprovals ? 1 : 0,
      rules.impactBps,
      rules.impactApprover,
      id,
    );
  }
}
