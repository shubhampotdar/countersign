/**
 * Checking the file a merge would write (writing it, reading it back, the
 * self-check and the merge-time checks) takes tens of seconds at the cell
 * limit, longer than the web app waits for a page. The change request and
 * the merge preview answer by their deadline with what is already known and
 * say the merged file is still being checked; the work goes on in the worker
 * and the next ask finds it done. Merging is held meanwhile, and the merge
 * itself waits for the check, whatever the deadline.
 */
import { afterAll, beforeAll, expect, it, vi } from 'vitest';
import { CHECKING_MERGED_FILE } from '../../src/server/workflow/merge-rules';
import { makeXlsx } from '../helpers';
import {
  addPeople,
  ApiClient,
  openTestServices,
  startTestServer,
  type TestServer,
  type TestServices,
} from './harness';

let services: TestServices;
let server: TestServer;
let ana: ApiClient;

/** how long a page waits here for the merged file, against the self-check's own time */
const DEADLINE_MS = 300;
const SELF_CHECK_MS = 3_000;

beforeAll(async () => {
  services = openTestServices();
  server = await startTestServer(services);
  services.db.users.insertAccount({
    id: 'ana',
    name: 'Ana Owner',
    title: '',
    team: '',
    initials: 'A',
    color: '#000',
    email: 'ana@example.com',
    role: 'member',
    passwordHash: await services.identity.passwords.hash('a long password'),
  });
  addPeople(services, [['vp', 'Vera', 'VP']]);
  ana = new ApiClient(server);
  await ana.call('POST', '/auth/sign-in', {
    json: { email: 'ana@example.com', password: 'a long password' },
  });
});

/** An answer from the server, and how long it took. */
async function asked(method: string, url: string, json?: unknown) {
  const started = Date.now();
  const reply = await ana.call(method, url, json === undefined ? {} : { json });
  expect(reply.status, JSON.stringify(reply.json)).toBe(200);
  return { took: Date.now() - started, json: reply.json as Record<string, unknown> };
}

afterAll(async () => {
  vi.restoreAllMocks();
  await server.close();
  services.close();
});

it(
  'answers by its deadline while the merged file is checked, holds the merge, and finds the answer on the next ask',
  { timeout: 20_000 },
  async () => {
    const { wf } = services;
    const ws = wf.createWorkspace('Deals', '', { members: { ana: 'owner', vp: 'owner' } });
    const file = await wf.addFile(ws.id, 'Book.xlsx', await makeXlsx({ S: [[1, 2]] }), 'ana');
    const crs = [];
    for (const [addr, input] of [
      ['A1', '10'],
      ['B1', '20'],
    ]) {
      const draft = wf.startDraft(file.id, addr, 'ana');
      await wf.editDraft(draft.id, [{ kind: 'set', sheet: 'S', addr, input }], addr, 'ana');
      const cr = await wf.openChangeRequest(draft.id, addr, '', ['vp'], 'ana');
      wf.review(cr.id, 'approved', '', 'vp', wf.draft(cr.draftId).headVersionId);
      crs.push(cr);
    }
    await wf.merge(crs[0].id, {}, 'vp');
    const crId = crs[1].id;

    // the self-check of the written file takes longer than the deadline, as at the cell limit
    const run = services.engine.run.bind(services.engine);
    let checks = 0;
    vi.spyOn(services.engine, 'run').mockImplementation((async (name: string, args: unknown) => {
      if (name === 'selfCheck') {
        checks++;
        await new Promise((resolve) => setTimeout(resolve, SELF_CHECK_MS));
      }
      return run(name as never, args as never);
    }) as typeof services.engine.run);
    wf.answerWithinMs = DEADLINE_MS;

    const preview = () =>
      asked('POST', `/change-requests/${crId}/merge-preview`, { resolutions: {} });
    const page = () => asked('GET', `/change-requests/${crId}`);

    // both answer by the deadline, saying the merged file is being checked: merging is held
    for (const ask of [preview, page]) {
      const { took, json } = await ask();
      expect(took).toBeLessThan(DEADLINE_MS + 1_000);
      expect(json).toMatchObject({ checkingMergedFile: true, blockers: [CHECKING_MERGED_FILE] });
    }
    // the next ask shares the check already running: it is not started again
    expect(checks).toBe(1);

    // once it is done, the next ask has the answer
    await vi.waitFor(
      async () =>
        expect((await preview()).json).toMatchObject({ checkingMergedFile: false, blockers: [] }),
      { timeout: SELF_CHECK_MS * 2, interval: 200 },
    );
    expect((await page()).json).toMatchObject({ checkingMergedFile: false, blockers: [] });
    expect(checks).toBe(1);
  },
);

it(
  'lets the merge itself wait for the check, whatever the deadline',
  { timeout: 20_000 },
  async () => {
    const { wf } = services;
    wf.answerWithinMs = DEADLINE_MS;
    const ws = wf.createWorkspace('Later', '', { members: { ana: 'owner', vp: 'owner' } });
    const file = await wf.addFile(ws.id, 'Two.xlsx', await makeXlsx({ S: [[1, 2]] }), 'ana');
    const crs = [];
    for (const [addr, input] of [
      ['A1', '10'],
      ['B1', '20'],
    ]) {
      const draft = wf.startDraft(file.id, addr, 'ana');
      await wf.editDraft(draft.id, [{ kind: 'set', sheet: 'S', addr, input }], addr, 'ana');
      const cr = await wf.openChangeRequest(draft.id, addr, '', ['vp'], 'ana');
      wf.review(cr.id, 'approved', '', 'vp', wf.draft(cr.draftId).headVersionId);
      crs.push(cr);
    }
    await wf.merge(crs[0].id, {}, 'vp');
    const merged = await ana.call('POST', `/change-requests/${crs[1].id}/merge`, {
      json: { resolutions: {} },
    });
    expect(merged.status, JSON.stringify(merged.json)).toBe(200);
  },
);
