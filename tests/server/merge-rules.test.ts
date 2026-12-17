/**
 * The workspace's rule that checks must pass before a merge, for every way a check can end.
 * A check that did not run (D14: a file too costly to recalculate) has not passed: it blocks the
 * merge as a failure does, with its reason, until an owner turns the rule off for the workspace.
 */
import { beforeEach, describe, expect, it } from 'vitest';
import type { CheckEnd } from '../../src/server/db/tables/check-runs';
import { crSummary } from '../../src/server/api/views';
import type { Workflow } from '../../src/server/workflow';
import { makeXlsx } from '../helpers';
import { addPeople, openTestServices, PATIENT_TEST_MS } from './harness';

const TOO_COSTLY = 'Its formulas reference too many cells to recalculate in time';

let wf: Workflow;
let workspaceId: number;
let crId: number;

beforeEach(async () => {
  const services = openTestServices();
  wf = services.wf;
  addPeople(services, [
    ['ana', 'Ana', 'Analyst'],
    ['vp', 'Vera', 'VP'],
  ]);
  workspaceId = wf.createWorkspace('Rules', '', { members: { ana: 'owner', vp: 'owner' } }).id;
  const file = await wf.addFile(
    workspaceId,
    'Model.xlsx',
    await makeXlsx({ S: [['Rent', 1]] }),
    'ana',
  );
  const draft = wf.startDraft(file.id, 'Rent', 'ana');
  await wf.addDraftVersion(
    draft.id,
    await makeXlsx({ S: [['Rent', 2]] }),
    'Rent',
    'ana',
    'upload',
    'Model.xlsx',
  );
  crId = (await wf.openChangeRequest(draft.id, 'Rent', '', ['vp'], 'ana')).id;
  await wf.review(crId, 'approved', '', 'vp', wf.draft(wf.cr(crId).draftId).headVersionId);
}, PATIENT_TEST_MS);

/** The latest run of each check on the request's head version. */
function latestRuns() {
  const draft = wf.draft(wf.cr(crId).draftId);
  return wf.db.checkRuns.latest(crId, draft.headVersionId);
}

/** Make the first check end as `end` says, as if the engine had reported it. */
function endFirstCheck(end: Partial<CheckEnd> & Pick<CheckEnd, 'status'>): string {
  const [run] = latestRuns();
  wf.db.checkRuns.finish(run.id, { summary: '', findings: [], ...end });
  return run.name;
}

describe('checks that must pass before a merge', () => {
  it('let a merge through when every check passed or had nothing to check', () => {
    expect(latestRuns().every((run) => run.status === 'passed' || run.status === 'neutral')).toBe(
      true,
    );
    expect(wf.mergeBlockers(crId).blockers).toEqual([]);
  });

  it('block it when a check did not run, giving the check’s reason', async () => {
    const name = endFirstCheck({ status: 'not-run', summary: TOO_COSTLY });
    const blocker = `The check “${name}” did not run. ${TOO_COSTLY}.`;
    expect(wf.mergeBlockers(crId).blockers).toEqual([blocker]);
    await expect(wf.merge(crId, {}, 'vp')).rejects.toMatchObject({
      status: 409,
      extra: { blockers: [blocker] },
    });
    const summary = await crSummary(wf, wf.cr(crId));
    expect([summary.ready, summary.checks.notRun, summary.checks.failed]).toEqual([false, 1, 0]);
  });

  it('block it when a check failed, or is still running', () => {
    const name = endFirstCheck({ status: 'failed', summary: 'One check row is not zero.' });
    expect(wf.mergeBlockers(crId).blockers).toEqual([`1 check failed: ${name}.`]);
    const [run] = latestRuns();
    wf.db.checkRuns.start({
      crId,
      versionId: run.versionId,
      key: run.checkKey,
      name: run.name,
      runner: run.runner,
    });
    expect(wf.mergeBlockers(crId).blockers).toEqual(['Checks are still running.']);
  });

  it('stop blocking once an owner turns the rule off, which is the only way past it', async () => {
    endFirstCheck({ status: 'not-run', summary: `${TOO_COSTLY}.` });
    wf.updateWorkspaceSettings(workspaceId, { requireChecks: false });
    expect(wf.mergeBlockers(crId).blockers).toEqual([]);
    const merged = await wf.merge(crId, {}, 'vp');
    expect(wf.file(wf.cr(crId).fileId).mainVersionId).toBe(merged.id);
  });
});
