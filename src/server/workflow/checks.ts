/**
 * Checks run on the head version of a change request each time it changes,
 * like CI on a pull request. The built-in checks come with each file's
 * engine. Every check is recorded as running first, then with its outcome,
 * per version, so the page shows the checks of what is being reviewed.
 */
import { stillAllowed } from '../work/request-context';
import type { CheckRun } from '../../shared/api/change-requests';
import type { ReportCheckBody } from '../../shared/api/checks';
import { HttpError } from '../errors';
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
    source: run.source,
    detailsUrl: run.detailsUrl,
    reportedBy: run.reportedBy,
  }));
}

/** The key a reported check is stored under, apart from every built-in check's. */
const reportedKey = (name: string): string => `reported:${name}`;

/**
 * Record a check another system reported on a version of an open change
 * request's draft (D20). The latest report of a name on a version counts.
 */
export async function reportCheck(
  core: WorkflowCore,
  crId: number,
  report: ReportCheckBody,
  actor: string,
): Promise<CheckRun> {
  const { db, records } = core;
  const cr = records.cr(crId);
  if (cr.status !== 'open')
    throw new HttpError(
      'conflict',
      'This change request is no longer open, so checks cannot be reported on it.',
      { reason: 'request_not_open' },
    );
  const draft = records.draft(cr.draftId);
  const version = records.versionOf(cr.fileId, report.versionId ?? draft.headVersionId);
  if (version.draftId !== draft.id) throw new HttpError('not_found', 'Version not found');
  const file = records.file(cr.fileId);
  const builtIn = await core.results.of('checkList', { kind: file.kind });
  if (builtIn.some((c) => c.name.toLowerCase() === report.name.toLowerCase()))
    throw new HttpError(
      'invalid_request',
      `“${report.name}” is the name of a built-in check. Report under another name.`,
      {
        fields: [{ path: 'name', message: 'is the name of a built-in check' }],
      },
    );
  stillAllowed();
  if (
    records.cr(crId).status !== 'open' ||
    (records.draft(draft.id).headVersionId !== draft.headVersionId &&
      report.versionId === undefined)
  )
    throw new HttpError(
      'conflict',
      'This change request changed while the check was recorded; report it again.',
      { reason: records.cr(crId).status === 'open' ? 'head_moved' : 'request_not_open' },
    );
  const id = db.checkRuns.report({
    crId,
    versionId: version.id,
    key: reportedKey(report.name),
    name: report.name,
    status: report.status,
    summary: report.summary,
    detailsUrl: report.detailsUrl,
    reportedBy: actor,
  });
  if (report.status !== 'running')
    records.event(
      'cr.check_reported',
      actor,
      { workspace: cr.workspaceId, file: cr.fileId, cr: crId },
      { name: report.name, status: report.status, versionId: version.id },
    );
  const run = latestChecks(core, crId, version.id).find((c) => c.id === id);
  if (!run) throw new Error('A reported check was not stored');
  return run;
}

/**
 * The checks the workspace requires by name that have not passed on the
 * version under review: missing, running, failed or neutral.
 */
export function expectedChecks(core: WorkflowCore, crId: number): string[] {
  const { records } = core;
  const cr = records.cr(crId);
  const { requiredChecks } = records.workspace(cr.workspaceId);
  if (!requiredChecks.length) return [];
  const draft = records.draft(cr.draftId);
  const passed = new Set(
    latestChecks(core, crId, draft.headVersionId)
      .filter((c) => c.source === 'reported' && c.status === 'passed')
      .map((c) => c.name),
  );
  return requiredChecks.filter((name) => !passed.has(name));
}
