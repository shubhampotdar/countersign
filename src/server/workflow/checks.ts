/**
 * Checks run on the head version of a change request each time it changes,
 * like CI on a pull request. The built-in checks come with each file's
 * engine. Every check is recorded as running first, then with its outcome,
 * per version, so the page shows the checks of what is being reviewed.
 */
import { type CheckOutcome, engineFor, type FileKind } from '../../engine';
import type { CheckRun } from '../../shared/api/change-requests';
import { errorFields } from '../log';
import type { WorkflowCore } from './core';

/** The runner recorded for the built-in checks. */
export const BUILT_IN_RUNNER = 'In-process runner';

/**
 * Run every built-in check of the file's kind on base -> head. A check that
 * throws has failed; what it threw can quote the file, so the record says only
 * that it could not finish, and the log has the error's class.
 */
async function runBuiltInChecks<K extends FileKind>(
  core: WorkflowCore,
  crId: number,
  kind: K,
  baseBlob: string,
  headBlob: string,
): Promise<CheckOutcome[]> {
  const engine = engineFor(kind);
  const [base, head] = await Promise.all([
    core.models.get(kind, baseBlob),
    core.models.get(kind, headBlob),
  ]);
  const diff = engine.diff(base, head);
  return engine.checks.map((check): CheckOutcome => {
    try {
      return check.run({ kind, base, head, diff });
    } catch (error) {
      core.log.error('A check crashed', { crId, check: check.key, ...errorFields(error) });
      return { status: 'failed', summary: 'The check could not finish.', findings: [] };
    }
  });
}

export async function runChecks(core: WorkflowCore, crId: number): Promise<void> {
  const { db, records } = core;
  const cr = records.cr(crId);
  const draft = records.draft(cr.draftId);
  const file = records.file(cr.fileId);
  const head = records.version(draft.headVersionId);
  const base = records.version(draft.baseVersionId);
  const checks = engineFor(file.kind).checks;
  const runIds = checks.map((check) =>
    db.checkRuns.start({
      crId,
      versionId: head.id,
      key: check.key,
      name: check.name,
      runner: BUILT_IN_RUNNER,
    }),
  );
  const outcomes = await runBuiltInChecks(core, crId, file.kind, base.blob, head.blob);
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
