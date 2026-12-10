/**
 * Checks run on the head version of a change request each time it changes,
 * like CI on a pull request. The built-in checks come with each file's
 * engine. Every check is recorded as running first, then with its outcome,
 * per version, so the page shows the checks of what is being reviewed.
 */
import type { CheckRun } from '../../shared/api/change-requests';
import type { WorkflowCore } from './core';

/** The runner recorded for the built-in checks. */
export const BUILT_IN_RUNNER = 'In-process runner';

export async function runChecks(core: WorkflowCore, crId: number): Promise<void> {
  const { db, records } = core;
  const cr = records.cr(crId);
  const draft = records.draft(cr.draftId);
  const file = records.file(cr.fileId);
  const head = records.version(draft.headVersionId);
  const base = records.version(draft.baseVersionId);
  const checks = await core.results.of('checkList', { kind: file.kind });
  const runIds = checks.map((check) =>
    db.checkRuns.start({
      crId,
      versionId: head.id,
      key: check.key,
      name: check.name,
      runner: BUILT_IN_RUNNER,
    }),
  );
  // a check that throws has failed; what it threw can quote the file, so the log has its class only
  const { outcomes, crashed } = await core.results.of('checks', {
    kind: file.kind,
    base: base.blob,
    head: head.blob,
  });
  for (const crash of crashed)
    core.log.error('A check crashed', { crId, check: crash.key, ...crash });
  // one outcome per check, in the order of the engine's list
  for (const [i, outcome] of outcomes.entries()) db.checkRuns.finish(runIds[i], outcome);
  const count = (status: string): number => outcomes.filter((o) => o.status === status).length;
  records.event(
    'cr.checks',
    null,
    { workspace: file.workspaceId, file: file.id, cr: crId },
    {
      versionId: head.id,
      passed: count('passed'),
      failed: count('failed'),
      notRun: count('not-run'),
      total: outcomes.length,
    },
  );
}

/** The latest run of each check on one version. */
export function latestChecks(core: WorkflowCore, crId: number, versionId: number): CheckRun[] {
  return core.db.checkRuns.latest(crId, versionId).map((run) => ({
    id: run.id,
    checkKey: run.checkKey,
    name: run.name,
    status: run.status,
    summary: run.summary,
    details: run.details ? JSON.parse(run.details) : [],
    runner: run.runner,
    startedAt: run.startedAt,
    completedAt: run.completedAt,
  }));
}
