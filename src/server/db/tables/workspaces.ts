/** Workspaces: a set of files and the rules for merging into them. */
import type { WorkspaceRole } from '../../../shared/api/members';
import type { Connection, SqlValue } from '../connection';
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
  /** two edits to different sentences of one Word paragraph are combined, not asked about */
  combineWords: boolean;
  /** reported checks, by name, that must have passed before merging (D20) */
  requiredChecks: string[];
  /** for some of them, the account whose reports alone count */
  requiredCheckReporters: Record<string, string>;
  /** goes up with each change of the rules */
  settingsRevision: number;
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
  | 'combineWords'
  | 'requiredChecks'
  | 'requiredCheckReporters'
>;

export class Workspaces {
  private readonly flagged: FlagReader<
    Omit<WorkspaceRow, 'requiredChecks' | 'requiredCheckReporters'> & { requiredChecks: string },
    'requireChecks' | 'dismissStaleApprovals' | 'onlyOwnersMerge' | 'combineWords'
  >;

  /** Rows with their flags as booleans and their list of checks parsed. */
  private readonly rows = {
    get: (query: string, ...params: SqlValue[]): WorkspaceRow | undefined => {
      const row = this.flagged.get(query, ...params);
      return row && parsed(row);
    },
    all: (query: string, ...params: SqlValue[]): WorkspaceRow[] =>
      this.flagged.all(query, ...params).map(parsed),
  };

  constructor(private readonly sql: Connection) {
    this.flagged = new FlagReader(sql, [
      'requireChecks',
      'dismissStaleApprovals',
      'onlyOwnersMerge',
      'combineWords',
    ]);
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
    /** the account that created it; none for one the seed made */
    createdBy?: string | null;
  }): number {
    return this.sql.run(
      'INSERT INTO workspaces (name, description, required_approvals, require_checks, created_at, created_by) VALUES (?,?,?,?,?,?)',
      w.name,
      w.description,
      w.requiredApprovals,
      w.requireChecks ? 1 : 0,
      timestamp(),
      w.createdBy ?? null,
    ).id;
  }

  /** The account that created a workspace: null for one the seed made, or made before this was kept. */
  createdBy(id: number): string | null {
    return (
      this.sql.get<{ createdBy: string | null }>(
        'SELECT created_by AS createdBy FROM workspaces WHERE id = ?',
        id,
      )?.createdBy ?? null
    );
  }

  /** How many workspaces an account has created. */
  countCreatedBy(userId: string): number {
    return (
      this.sql.get<{ n: number }>(
        'SELECT COUNT(*) AS n FROM workspaces WHERE created_by = ?',
        userId,
      )?.n ?? 0
    );
  }

  /** Set the rules, if they are still at `revision` when given; whether they were set. */
  setRules(id: number, rules: WorkspaceRules, revision?: number): boolean {
    return (
      this.sql.run(
        `UPDATE workspaces SET required_approvals = ?, require_checks = ?, dismiss_stale_approvals = ?, impact_bps = ?, impact_approver = ?, only_owners_merge = ?, combine_words = ?, required_checks = ?,
           settings_revision = settings_revision + 1
         WHERE id = ? AND (? IS NULL OR settings_revision = ?)`,
        rules.requiredApprovals,
        rules.requireChecks ? 1 : 0,
        rules.dismissStaleApprovals ? 1 : 0,
        rules.impactBps,
        rules.impactApprover,
        rules.onlyOwnersMerge ? 1 : 0,
        rules.combineWords ? 1 : 0,
        // each check is its name, or its name and reporter
        JSON.stringify(
          rules.requiredChecks.map((name) => {
            const reporter = rules.requiredCheckReporters[name];
            return reporter ? { name, reporter } : name;
          }),
        ),
        id,
        revision ?? null,
        revision ?? null,
      ).changes === 1
    );
  }
}

type StoredCheck = string | { name: string; reporter: string };

function parsed<T extends { requiredChecks: string }>(
  row: T,
): Omit<T, 'requiredChecks'> & {
  requiredChecks: string[];
  requiredCheckReporters: Record<string, string>;
} {
  const checks = JSON.parse(row.requiredChecks) as StoredCheck[];
  // who created it is read on its own (createdBy), never shown with it
  const { createdBy: _, ...shown } = row as T & { createdBy?: unknown };
  const rest = shown as unknown as T;
  return {
    ...rest,
    requiredChecks: checks.map((c) => (typeof c === 'string' ? c : c.name)),
    requiredCheckReporters: Object.fromEntries(
      checks.flatMap((c) => (typeof c === 'string' ? [] : [[c.name, c.reporter]])),
    ),
  };
}
