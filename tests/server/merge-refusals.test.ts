/**
 * A merge that would be refused says so before anyone clicks Merge, in the
 * words the refusal uses, and every refusal after a click is audited.
 *  - A written file that fails its self-check names up to three problems,
 *    then how many more, then what to do; the full list stays in the body.
 *  - The preview runs the self-check on the written file the merge-time
 *    checks already made, kept with it, so neither the preview nor the merge
 *    reads that file twice.
 *  - The merge route writes `merge-refused` to the audit log, with the
 *    reason code and the first problems, for whatever refusal it gives.
 */
import { afterEach, expect, it, vi } from 'vitest';
import { xlsxEngine } from '../../src/engine/xlsx/engine';
import type { EngineWork } from '../../src/server/work/engine-work';
import { Workflow } from '../../src/server/workflow';
import { HttpError } from '../../src/server/errors';
import { makeXlsx } from '../helpers';
import {
  addPeople,
  ApiClient,
  openTestServices,
  startTestServer,
  type TestServices,
} from './harness';

let services: TestServices;
afterEach(() => {
  vi.restoreAllMocks();
  services.close();
});

const PROBLEMS = [
  'Sheet1!B1 is missing.',
  'Sheet1!B2 holds 7, not 0.07',
  'A defined name is missing',
  'A note is missing',
  'A rule is missing',
];
const REFUSAL =
  'The merged file fails its self-check: Sheet1!B1 is missing; Sheet1!B2 holds 7, not 0.07; A defined name is missing, and 2 more. ' +
  'Main is not changed. To merge these changes, start a new draft from Main as it is now, make the same changes there in Excel, and upload the result: with nothing new on Main since, it merges as that file, byte for byte.';

/**
 * The engine, counting its tasks; with `fail`, every self-check of a written
 * file fails, saying `wayThrough` when given.
 */
function engineWith(
  engine: EngineWork,
  runs: string[],
  fail: boolean,
  wayThrough?: string,
): EngineWork {
  const check = {
    ok: false,
    confirmed: { fromMain: 0, fromDraft: 0, decisions: 0 },
    residue: PROBLEMS,
    ...(wayThrough === undefined ? {} : { wayThrough }),
  };
  return {
    ready: () => engine.ready(),
    close: () => engine.close(),
    destroy: () => engine.destroy(),
    run: (async (name: string, args: unknown) => {
      runs.push(name);
      const value = (await engine.run(name as never, args as never)) as Record<string, unknown>;
      if (!fail) return value;
      if (name === 'selfCheck') return check;
      if (name === 'writeMerge') return { ...value, blob: null, check };
      return value;
    }) as EngineWork['run'],
  };
}

/** Two approved change requests on one workbook; the first merged, so the second is written by merging. */
async function secondOfTwo(wf: Workflow) {
  addPeople(services, [
    ['ana', 'Ana', 'Analyst'],
    ['vp', 'Vera', 'VP'],
  ]);
  const ws = wf.createWorkspace('Test', '', { members: { ana: 'owner', vp: 'owner' } });
  const book = await makeXlsx({
    Sheet1: [
      ['Rent', 100],
      ['Vacancy', 0.05],
    ],
  });
  const file = await wf.addFile(ws.id, 'Model.xlsx', book, 'ana');
  const crs = [];
  for (const [addr, input] of [
    ['B1', '110'],
    ['B2', '0.07'],
  ]) {
    const draft = wf.startDraft(file.id, addr, 'ana');
    await wf.editDraft(draft.id, [{ kind: 'set', sheet: 'Sheet1', addr, input }], addr, 'ana');
    const cr = await wf.openChangeRequest(draft.id, addr, '', ['vp'], 'ana');
    await wf.review(cr.id, 'approved', '', 'vp', wf.draft(cr.draftId).headVersionId);
    crs.push(cr);
  }
  await wf.merge(crs[0].id, {}, 'vp');
  return crs[1].id;
}

it('names three problems, how many more, and what to do; the body keeps them all', async () => {
  services = openTestServices();
  const wf = new Workflow(
    services.db,
    services.blobs,
    services.log,
    engineWith(services.engine, [], true),
  );
  const crId = await secondOfTwo(wf);
  // the preview says it, so the button never looks fine
  expect((await wf.allBlockers(crId)).blockers).toEqual([REFUSAL]);
  // and a merge asked for anyway is refused in the same words, with every problem in the body
  await expect(wf.merge(crId, {}, 'vp')).rejects.toMatchObject({
    message: REFUSAL,
    extra: { reason: 'self_check_failed', residue: PROBLEMS },
  });
  expect(services.db.merges.latest(crId)?.ok).toBeFalsy();
});

it('gives the engine’s way through instead of its own advice, when the engine has one', async () => {
  services = openTestServices();
  const way =
    'Renaming the sheet “A” to “B” cannot be merged by Countersign yet. Make the change in Excel on top of Main as it is now, and propose that file instead.';
  const wf = new Workflow(
    services.db,
    services.blobs,
    services.log,
    engineWith(services.engine, [], true, way),
  );
  const crId = await secondOfTwo(wf);
  const refusal =
    'The merged file fails its self-check: Sheet1!B1 is missing; Sheet1!B2 holds 7, not 0.07; A defined name is missing, and 2 more. ' +
    `Main is not changed. ${way}`;
  // one piece of advice, the engine's: the problems, then that Main is not changed, then the way through
  expect((await wf.allBlockers(crId)).blockers).toEqual([refusal]);
  await expect(wf.merge(crId, {}, 'vp')).rejects.toMatchObject({
    message: refusal,
    extra: { reason: 'self_check_failed', residue: PROBLEMS },
  });
});

it('runs the self-check once per written file, for the preview and the merge alike', async () => {
  services = openTestServices();
  const runs: string[] = [];
  const wf = new Workflow(
    services.db,
    services.blobs,
    services.log,
    engineWith(services.engine, runs, false),
  );
  const crId = await secondOfTwo(wf);
  const parse = vi.spyOn(xlsxEngine, 'parse');
  runs.length = 0;
  expect((await wf.allBlockers(crId)).blockers).toEqual([]);
  await wf.allBlockers(crId);
  expect(runs.filter((r) => r === 'selfCheck')).toHaveLength(1);
  // the merged file was read once, for the merge-time checks and the self-check together
  expect(parse).toHaveBeenCalledTimes(1);
  await wf.merge(crId, {}, 'vp');
  // the merge stores the file it checked: it does not read it again
  expect(parse).toHaveBeenCalledTimes(1);
});

it('audits every refusal of the merge route, with its reason and first problems', async () => {
  services = openTestServices();
  const server = await startTestServer(services);
  try {
    const hash = await services.identity.passwords.hash('a long password');
    services.db.users.insertAccount({
      id: 'ana',
      name: 'Ana Owner',
      title: '',
      team: '',
      initials: 'A',
      color: '#000',
      email: 'ana@example.com',
      role: 'member',
      passwordHash: hash,
    });
    const ana = new ApiClient(server);
    await ana.call('POST', '/auth/sign-in', {
      json: { email: 'ana@example.com', password: 'a long password' },
    });
    const ws = services.wf.createWorkspace('Deals', '', { members: { ana: 'owner' } });
    const file = await services.wf.addFile(ws.id, 'Book.xlsx', await makeXlsx({ S: [[1]] }), 'ana');
    const draft = services.wf.startDraft(file.id, 'edit', 'ana');
    await services.wf.editDraft(
      draft.id,
      [{ kind: 'set', sheet: 'S', addr: 'A1', input: '2' }],
      'e',
      'ana',
    );
    const cr = await services.wf.openChangeRequest(draft.id, 'Edit', '', [], 'ana');
    const audited = () =>
      services.db.audit
        .newest({}, 50)
        .filter((e) => e.action === 'merge-refused')
        .map((e) => ({ target: e.targetId, ...JSON.parse(e.detail) }));

    // the rules: no approval yet
    const blocked = await ana.call('POST', `/change-requests/${cr.id}/merge`, {
      json: { resolutions: {} },
    });
    expect(blocked.status).toBe(409);
    expect(audited()).toEqual([
      {
        target: String(cr.id),
        reason: 'merge_blocked',
        problems: 'Needs 1 more approval from someone who did not write this change.',
        more: 0,
      },
    ]);

    // the written file's self-check, whatever the merge refuses with is audited the same way
    vi.spyOn(services.wf, 'merge').mockRejectedValue(
      new HttpError('conflict', REFUSAL, { residue: PROBLEMS, reason: 'self_check_failed' }),
    );
    await ana.call('POST', `/change-requests/${cr.id}/merge`, { json: { resolutions: {} } });
    expect(audited()[0]).toEqual({
      target: String(cr.id),
      reason: 'self_check_failed',
      problems: 'Sheet1!B1 is missing.; Sheet1!B2 holds 7, not 0.07; A defined name is missing',
      more: 2,
    });
  } finally {
    await server.close();
  }
});
