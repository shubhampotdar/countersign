/**
 * Required checks (D20) and whose reports count for them: the account a
 * workspace names for a check, or, when it names none, anyone but the change
 * request's author, whose own report counts no more than their own approval.
 */
import { beforeEach, describe, expect, it } from 'vitest';
import type { Workflow } from '../../src/server/workflow';
import { HttpError } from '../../src/server/errors';
import { makeXlsx } from '../helpers';
import { addPeople, openTestServices, PATIENT_TEST_MS } from './harness';

let wf: Workflow;
let workspaceId: number;
let crId: number;

const report = (status: 'passed' | 'failed', by: string, name = 'ci/build') =>
  wf.reportCheck(crId, { name, status, summary: '', detailsUrl: null }, by);

const refusal = (fn: () => unknown): string | undefined => {
  try {
    fn();
  } catch (e) {
    if (e instanceof HttpError) return e.message;
    throw e;
  }
  return undefined;
};

beforeEach(async () => {
  const services = openTestServices();
  wf = services.wf;
  addPeople(services, [
    ['ana', 'Ana', 'Owner'],
    ['pri', 'Pri', 'Author'],
    ['ci', 'CI', 'Build server'],
    ['vic', 'Vic', 'Viewer'],
  ]);
  workspaceId = wf.createWorkspace('Deals', '', {
    members: { ana: 'owner', pri: 'editor', ci: 'editor', vic: 'viewer' },
  }).id;
  wf.updateWorkspaceSettings(workspaceId, { requiredApprovals: 0, requiredChecks: ['ci/build'] });
  const file = await wf.addFile(workspaceId, 'M.xlsx', await makeXlsx({ S: [['A', 1]] }), 'ana');
  const draft = wf.startDraft(file.id, 'd', 'pri');
  await wf.addDraftVersion(draft.id, await makeXlsx({ S: [['A', 2]] }), 'v', 'pri', 'upload');
  crId = (await wf.openChangeRequest(draft.id, 'Change', '', [], 'pri')).id;
}, PATIENT_TEST_MS);

describe('a required check', () => {
  it('is not passed by its author’s own report, which is kept and shown as not counting', async () => {
    await report('failed', 'ci');
    const own = await report('passed', 'pri');
    expect(own.counts).toBe(false);
    expect(wf.expectedChecks(crId)).toEqual(['ci/build']);
    const draft = wf.draft(wf.cr(crId).draftId);
    const shown = wf.latestChecks(crId, draft.headVersionId).filter((c) => c.name === 'ci/build');
    expect(shown.map((c) => [c.status, c.reportedBy, c.counts])).toEqual([
      ['failed', 'ci', true],
      ['passed', 'pri', false],
    ]);
    // someone else's report counts
    await report('passed', 'ana');
    expect(wf.expectedChecks(crId)).toEqual([]);
  });

  it('counts only the reports of the account named for it', async () => {
    wf.updateWorkspaceSettings(workspaceId, { requiredCheckReporters: { 'ci/build': 'ci' } });
    expect(wf.workspace(workspaceId).requiredCheckReporters).toEqual({ 'ci/build': 'ci' });
    expect((await report('passed', 'ana')).counts).toBe(false);
    expect(wf.expectedChecks(crId)).toEqual(['ci/build']);
    expect((await report('passed', 'ci')).counts).toBe(true);
    expect(wf.expectedChecks(crId)).toEqual([]);
    // dropping the check drops whom it named
    wf.updateWorkspaceSettings(workspaceId, { requiredChecks: [] });
    expect(wf.workspace(workspaceId).requiredCheckReporters).toEqual({});
  });

  it('names as its reporter only a member who may contribute, for a check that is required', () => {
    expect(
      refusal(() =>
        wf.updateWorkspaceSettings(workspaceId, { requiredCheckReporters: { 'ci/build': 'vic' } }),
      ),
    ).toMatch(/cannot report checks/);
    expect(
      refusal(() =>
        wf.updateWorkspaceSettings(workspaceId, { requiredCheckReporters: { 'ci/lint': 'ci' } }),
      ),
    ).toMatch(/not a required check/);
  });
});

describe('a reported check’s name', () => {
  it('can never be a built-in check’s, however it is spelt', async () => {
    for (const name of [
      'No new formula errors',
      ' no NEW formula errors ',
      'No new formula errors.',
      'No-new-formula-errors',
    ])
      await expect(report('passed', 'ci', name), name).rejects.toThrow(/built-in check/);
  });
});
