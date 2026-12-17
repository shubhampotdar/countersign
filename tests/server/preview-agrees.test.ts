/**
 * The merge preview and the merge agree. A preview says the merge is
 * `ready` only once the file the merge would write has been checked for the
 * decisions it was asked about, and it names those decisions (`decisions`),
 * so a page can tell whether the preview it shows is the one for the
 * decisions it holds now. Decide, preview at once, merge: the merge does what
 * the preview said, or the preview said the merged file was still being
 * checked.
 */
import { afterEach, expect, it } from 'vitest';
import { decisionsToken } from '../../src/shared/api/change-requests';
import type { EngineWork } from '../../src/server/work/engine-work';
import { Workflow } from '../../src/server/workflow';
import { makeXlsx } from '../helpers';
import {
  addPeople,
  ApiClient,
  openTestServices,
  startTestServer,
  type TestServer,
  type TestServices,
  PATIENT_TEST_MS,
} from './harness';

let s: TestServices | undefined;
let server: TestServer | undefined;
afterEach(async () => {
  await server?.close();
  await s?.close();
  server = undefined;
  s = undefined;
}, PATIENT_TEST_MS);

/** A merge-time check that fails on the merged file, as one did in the browser flow. */
const FAILED = {
  key: 'xlsx.nothing-lost',
  name: 'Nothing is lost in writing',
  status: 'failed',
  summary: 'This version does not have 1 chart that the version before has.',
  findings: [],
};

/** The engine, with the merge-time checks answering after `delayMs`, and failing when `fail`. */
function slowChecks(engine: EngineWork, delayMs: number, fail: boolean): EngineWork {
  return {
    ready: () => engine.ready(),
    close: () => engine.close(),
    destroy: () => engine.destroy(),
    run: (async (name: string, args: unknown) => {
      const value = (await engine.run(name as never, args as never)) as Record<string, unknown>;
      if (name !== 'mergeChecks') return value;
      if (delayMs) await new Promise((resolve) => setTimeout(resolve, delayMs));
      return fail ? { ...value, outcomes: [FAILED] } : value;
    }) as EngineWork['run'],
  };
}

interface Preview {
  ready: boolean;
  decisions: string;
  unresolved: number;
  blockers: string[];
  checkingMergedFile: boolean;
  mainVersionId: number;
  draftVersionId: number;
  conflicts: Array<{ id: string; options: Array<{ key: string }> }>;
}

/**
 * Main and an approved draft that both changed Rent; checks required, and
 * failing on the merged file unless `fail` is false. Vera, an owner, is signed in.
 */
async function conflicted({ delayMs = 0, fail = true }: { delayMs?: number; fail?: boolean } = {}) {
  const services = openTestServices();
  s = services;
  const wf = new Workflow(
    services.db,
    services.blobs,
    services.log,
    slowChecks(services.engine, delayMs, fail),
  );
  addPeople(services, [['ana', 'Ana', 'Analyst']]);
  services.db.users.insertAccount({
    id: 'vp',
    name: 'Vera',
    title: 'VP',
    team: '',
    initials: 'V',
    color: '#000',
    email: 'vera@example.com',
    role: 'member',
    passwordHash: await services.identity.passwords.hash('a long password'),
  });
  const ws = wf.createWorkspace('T', '', {
    members: { ana: 'owner', vp: 'owner' },
    requireChecks: true,
  });
  const file = await wf.addFile(ws.id, 'Model.xlsx', await makeXlsx({ S: [['Rent', 100]] }), 'ana');
  const crs: Array<{ id: number }> = [];
  for (const input of ['110', '120']) {
    const draft = wf.startDraft(file.id, `Rent ${input}`, 'ana');
    await wf.editDraft(draft.id, [{ kind: 'set', sheet: 'S', addr: 'B1', input }], input, 'ana');
    const cr = await wf.openChangeRequest(draft.id, `Rent ${input}`, '', ['vp'], 'ana');
    wf.review(cr.id, 'approved', '', 'vp', wf.draft(draft.id).headVersionId);
    crs.push(cr);
  }
  await wf.merge(crs[0].id, {}, 'vp');
  server = await startTestServer({ ...services, wf });
  const vera = new ApiClient(server);
  await vera.call('POST', '/auth/sign-in', {
    json: { email: 'vera@example.com', password: 'a long password' },
  });
  const crId = crs[1].id;
  const preview = async (resolutions: Record<string, string>): Promise<Preview> => {
    const reply = await vera.call('POST', `/change-requests/${crId}/merge-preview`, {
      json: { resolutions },
    });
    expect(reply.status, JSON.stringify(reply.json)).toBe(200);
    return reply.json as Preview;
  };
  const merge = (resolutions: Record<string, string>, shown: Preview) =>
    vera.call('POST', `/change-requests/${crId}/merge`, {
      json: {
        resolutions,
        mainVersionId: shown.mainVersionId,
        draftVersionId: shown.draftVersionId,
      },
    });
  return { wf, preview, merge };
}

it('is not ready while a conflict is undecided, and names the decisions it reflects', async () => {
  const { preview } = await conflicted();
  const undecided = await preview({});
  expect(undecided.unresolved).toBe(1);
  // nothing stands in its way yet but the conflict: the merged file cannot be checked before it
  expect(undecided.blockers).toEqual([]);
  expect(undecided.ready).toBe(false);
  expect(undecided.decisions).toBe(decisionsToken({}));
});

it('decided, says what the merge then says: the merged file’s failed check', async () => {
  const { preview, merge } = await conflicted();
  const [conflict] = (await preview({})).conflicts;
  const decided = { [conflict.id]: conflict.options[0].key };
  const shown = await preview(decided);
  expect(shown.decisions).toBe(decisionsToken(decided));
  expect(shown.unresolved).toBe(0);
  expect(shown.ready).toBe(false);
  expect(shown.blockers).toEqual([expect.stringContaining('Nothing is lost in writing')]);
  const merged = await merge(decided, shown);
  expect(merged.status).toBe(409);
  expect(merged.json).toMatchObject({ reason: 'merge_blocked', blockers: shown.blockers });
});

it('decided, says the merged file is still being checked rather than ready, past its deadline', async () => {
  const { wf, preview, merge } = await conflicted({ delayMs: 300 });
  wf.answerWithinMs = 20;
  const [conflict] = (await preview({})).conflicts;
  const decided = { [conflict.id]: conflict.options[0].key };
  const shown = await preview(decided);
  expect(shown.decisions).toBe(decisionsToken(decided));
  expect(shown.checkingMergedFile).toBe(true);
  expect(shown.ready).toBe(false);
  // the merge waits for the check, and refuses as the preview would once it is done
  const merged = await merge(decided, shown);
  expect(merged.status).toBe(409);
  expect(merged.json).toMatchObject({ reason: 'merge_blocked' });
  const after = await preview(decided);
  expect(after.checkingMergedFile).toBe(false);
  expect((merged.json as { blockers: string[] }).blockers).toEqual(after.blockers);
});

it('names the same decisions the same way, whatever their order', () => {
  expect(decisionsToken({ b: 'main', a: 'branch' })).toBe(
    decisionsToken({ a: 'branch', b: 'main' }),
  );
  expect(decisionsToken({ a: 'main' })).not.toBe(decisionsToken({ a: 'branch' }));
  expect(decisionsToken({})).not.toBe(decisionsToken({ a: 'main' }));
});

it('is ready when nothing stands in the way of the decided merge, and the merge goes through', async () => {
  const { preview, merge } = await conflicted({ fail: false });
  const [conflict] = (await preview({})).conflicts;
  const decided = { [conflict.id]: conflict.options[0].key };
  const shown = await preview(decided);
  expect(shown.blockers).toEqual([]);
  expect(shown.ready).toBe(true);
  const merged = await merge(decided, shown);
  expect(merged.status, JSON.stringify(merged.json)).toBe(200);
});
