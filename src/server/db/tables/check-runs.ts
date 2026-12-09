/** Check runs: each check on each version of a change request, like CI on a pull request. */
import type { CheckOutcome } from '../../../engine';
import type { Connection } from '../connection';
import { timestamp } from '../time';

export type CheckStatus = 'running' | 'passed' | 'failed' | 'neutral';

export interface CheckRunRow {
  id: number;
  cr_id: number;
  version_id: number;
  check_key: string;
  name: string;
  status: CheckStatus;
  summary: string;
  /** JSON CheckFinding[] */
  details: string | null;
  runner: string;
  started_at: string;
  completed_at: string | null;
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

  finish(id: number, outcome: CheckOutcome): void {
    this.sql.run(
      'UPDATE check_runs SET status = ?, summary = ?, details = ?, completed_at = ? WHERE id = ?',
      outcome.status,
      outcome.summary,
      JSON.stringify(outcome.findings),
      timestamp(),
      id,
    );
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

  /** Every run on every version, oldest first. */
  ofChangeRequest(crId: number): CheckRunRow[] {
    return this.sql.all<CheckRunRow>('SELECT * FROM check_runs WHERE cr_id = ? ORDER BY id', crId);
  }
}
