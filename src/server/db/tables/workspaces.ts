/** Workspaces: a set of files and the rules for merging into them. */
import type { Connection } from '../connection';
import { timestamp } from '../time';

/** 0 or 1: SQLite has no boolean type. */
export type Flag = number;

export interface WorkspaceRow {
  id: number;
  name: string;
  description: string;
  required_approvals: number;
  require_checks: Flag;
  dismiss_stale_approvals: Flag;
  /** a move of more than this many basis points in a percentage key output needs `impact_approver` */
  impact_bps: number | null;
  impact_approver: string | null;
  created_at: string;
}

export type WorkspaceRules = Pick<
  WorkspaceRow,
  | 'required_approvals'
  | 'require_checks'
  | 'dismiss_stale_approvals'
  | 'impact_bps'
  | 'impact_approver'
>;

export class Workspaces {
  constructor(private readonly sql: Connection) {}

  get(id: number): WorkspaceRow | undefined {
    return this.sql.get<WorkspaceRow>('SELECT * FROM workspaces WHERE id = ?', id);
  }

  all(): WorkspaceRow[] {
    return this.sql.all<WorkspaceRow>('SELECT * FROM workspaces ORDER BY id');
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
      rules.required_approvals,
      rules.require_checks,
      rules.dismiss_stale_approvals,
      rules.impact_bps,
      rules.impact_approver,
      id,
    );
  }
}
