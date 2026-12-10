/** Check runs: each check on each version of a change request, like CI on a pull request. */
import type { CheckOutcome } from '../../../engine';
import type { Connection } from '../connection';
import { timestamp } from '../time';

export type CheckStatus = 'running' | 'passed' | 'failed' | 'neutral' | 'not-run';

/** How a check ended: what the engine reports, and any status this table stores. */
export type CheckEnd = Omit<CheckOutcome, 'status'> & { status: Exclude<CheckStatus, 'running'> };

export interface CheckRunRow {
  id: number;
  crId: number;
  versionId: number;
  checkKey: string;
  name: string;
  status: CheckStatus;
  summary: string;
  /** JSON CheckFinding[] */
  details: string | null;
  runner: string;
  startedAt: string;
  completedAt: string | null;
  source: 'built-in' | 'reported';
  detailsUrl: string | null;
  reportedBy: string | null;
}

export class CheckRuns {
  constructor(private readonly sql: Connection) {}

  /** Record a check as running; returns its id for `finish`. */
  start(r: { crId: number; versionId: number; key: string; name: string; runner: string }): number {
    return this.sql.run(
      "INSERT INTO check_runs (cr_id, version_id, check_key, name, status, runner, started_at) VALUES (?,?,?,?, 'running', ?, ?)",
      r.crId,
      r.versionId,
      r.key,
      r.name,
      r.runner,
      timestamp(),
    ).id;
  }

  finish(id: number, outcome: CheckEnd): void {
    this.sql.run(
      'UPDATE check_runs SET status = ?, summary = ?, details = ?, completed_at = ? WHERE id = ?',
      outcome.status,
      outcome.summary,
      JSON.stringify(outcome.findings),
      timestamp(),
      id,
    );
  }

  /**
   * Record a check another system reported (D20). A new report of the same
   * name on the same version is a new row; the latest one counts.
   */
  report(r: {
    crId: number;
    versionId: number;
    key: string;
    name: string;
    status: 'running' | 'passed' | 'failed' | 'neutral';
    summary: string;
    detailsUrl: string | null;
    reportedBy: string;
  }): number {
    const at = timestamp();
    return this.sql.run(
      `INSERT INTO check_runs (cr_id, version_id, check_key, name, status, summary, details, runner,
         started_at, completed_at, source, details_url, reported_by)
       VALUES (?,?,?,?,?,?, '[]', 'reported', ?,?, 'reported', ?,?)`,
      r.crId,
      r.versionId,
      r.key,
      r.name,
      r.status,
      r.summary,
      at,
      r.status === 'running' ? null : at,
      r.detailsUrl,
      r.reportedBy,
    ).id;
  }

  get(id: number): CheckRunRow | undefined {
    return this.sql.get<CheckRunRow>('SELECT * FROM check_runs WHERE id = ?', id);
  }

  /** The latest run of each check on one version, in the order the checks first ran. */
  latest(crId: number, versionId: number): CheckRunRow[] {
    return this.sql.all<CheckRunRow>(
      `SELECT * FROM check_runs WHERE cr_id = ? AND version_id = ? AND id IN
         (SELECT MAX(id) FROM check_runs WHERE cr_id = ? AND version_id = ? GROUP BY check_key)
       ORDER BY id`,
      crId,
      versionId,
      crId,
      versionId,
    );
  }

  /** Every run on one version, oldest first. */
  ofVersion(crId: number, versionId: number): CheckRunRow[] {
    return this.sql.all<CheckRunRow>(
      'SELECT * FROM check_runs WHERE cr_id = ? AND version_id = ? ORDER BY id',
      crId,
      versionId,
    );
  }

  /** Every run on every version, oldest first. */
  ofChangeRequest(crId: number): CheckRunRow[] {
    return this.sql.all<CheckRunRow>('SELECT * FROM check_runs WHERE cr_id = ? ORDER BY id', crId);
  }
}
