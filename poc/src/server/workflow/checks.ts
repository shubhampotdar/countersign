/**
 * Checks run on the head version of a change request each time it changes,
 * like CI on a pull request. The runner decides where they run; results are
 * stored per version so the page shows the checks of what is being reviewed.
 */
import { type CheckFinding, engineFor } from '../../engine';
import type { CheckRunRow } from '../rows';
import type { WorkflowCore } from './core';

export interface CheckRunView extends Omit<CheckRunRow, 'details'> {
  details: CheckFinding[];
}

export async function runChecks(core: WorkflowCore, crId: number): Promise<void> {
  const { db, records, runner } = core;
  const cr = records.cr(crId);
  const draft = records.draft(cr.draft_id);
  const file = records.file(cr.file_id);
  const head = records.version(draft.head_version_id);
  const base = records.version(draft.base_version_id);
  const started = db.now();
  // record every check as running first, so a slow runner shows progress
  const runIds = engineFor(file.kind).checks.map(
    (check) =>
      db.run(
        `INSERT INTO check_runs (cr_id, version_id, check_key, name, status, runner, started_at) VALUES (?,?,?,?, 'running', ?, ?)`,
        crId,
        head.id,
        check.key,
        check.name,
        runner.name,
        started,
      ).id,
  );
  const results = await runner.run({
    crId,
    versionId: head.id,
    kind: file.kind,
    baseBlob: base.blob,
    headBlob: head.blob,
  });
  // the runner returns one result per check, in the order of the engine's list
  for (const [i, result] of results.entries()) {
    db.run(
      'UPDATE check_runs SET status = ?, summary = ?, details = ?, completed_at = ? WHERE id = ?',
      result.outcome.status,
      result.outcome.summary,
      JSON.stringify(result.outcome.findings),
      db.now(),
      runIds[i],
    );
  }
  const count = (status: string): number =>
    results.filter((r) => r.outcome.status === status).length;
  records.event(
    'cr.checks',
    null,
    { workspace: file.workspace_id, file: file.id, cr: crId },
    { versionId: head.id, passed: count('passed'), failed: count('failed'), total: results.length },
  );
}

/** The latest run of each check on one version. */
export function latestChecks(core: WorkflowCore, crId: number, versionId: number): CheckRunView[] {
  return core.db
    .all<CheckRunRow>(
      `SELECT * FROM check_runs WHERE cr_id = ? AND version_id = ? AND id IN
        (SELECT MAX(id) FROM check_runs WHERE cr_id = ? AND version_id = ? GROUP BY check_key) ORDER BY id`,
      crId,
      versionId,
      crId,
      versionId,
    )
    .map((run) => ({ ...run, details: run.details ? JSON.parse(run.details) : [] }));
}
