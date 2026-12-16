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
import { CHECKING_MERGED_FILE, MERGED_FILE_UNCHECKED } from '../../src/server/workflow/merge-rules';
import { currentRequest } from '../../src/server/work/request-context';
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

/** A promise to hold work on, and what lets it go. */
class Gate {
  letGo: () => void = () => undefined;
  readonly held = new Promise<void>((resolve) => {
    this.letGo = resolve;
  });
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
      json: {
        resolutions: {},
        mainVersionId: services.wf.file(services.wf.cr(crs[1].id).fileId).mainVersionId,
        draftVersionId: services.wf.draft(services.wf.cr(crs[1].id).draftId).headVersionId,
      },
    });
    expect(merged.status, JSON.stringify(merged.json)).toBe(200);
  },
);

it(
  'starts the check again after a worker dies in it, and never reports a pass it did not reach',
  { timeout: 20_000 },
  async () => {
    const { wf } = services;
    vi.restoreAllMocks();
    wf.answerWithinMs = DEADLINE_MS;
    const ws = wf.createWorkspace('Killed', '', { members: { ana: 'owner', vp: 'owner' } });
    const file = await wf.addFile(ws.id, 'Three.xlsx', await makeXlsx({ S: [[1, 2]] }), 'ana');
    // two requests, the first merged: the second's merge writes a new file, which is self-checked
    const crs = [];
    for (const [addr, input] of [
      ['A1', '10'],
      ['B1', '20'],
    ]) {
      const draft = wf.startDraft(file.id, addr, 'ana');
      await wf.editDraft(draft.id, [{ kind: 'set', sheet: 'S', addr, input }], addr, 'ana');
      const made = await wf.openChangeRequest(draft.id, addr, '', ['vp'], 'ana');
      wf.review(made.id, 'approved', '', 'vp', wf.draft(made.draftId).headVersionId);
      crs.push(made);
    }
    await wf.merge(crs[0].id, {}, 'vp');
    const cr = crs[1];

    // the first self-check's worker dies after the page has answered; the second, before it does
    const run = services.engine.run.bind(services.engine);
    let checks = 0;
    vi.spyOn(services.engine, 'run').mockImplementation((async (name: string, args: unknown) => {
      if (name === 'selfCheck') {
        checks++;
        if (checks === 1) {
          await new Promise((resolve) => setTimeout(resolve, DEADLINE_MS * 3));
          throw new Error('Terminating worker thread');
        }
        if (checks === 2) throw new Error('Terminating worker thread');
      }
      return run(name as never, args as never);
    }) as typeof services.engine.run);
    const preview = () =>
      ana.call('POST', `/change-requests/${cr.id}/merge-preview`, { json: { resolutions: {} } });

    const first = await preview();
    expect(first.json, JSON.stringify(first.json)).toMatchObject({ checkingMergedFile: true });
    await vi.waitFor(() => expect(checks).toBe(1));
    await new Promise((resolve) => setTimeout(resolve, DEADLINE_MS * 3));
    // the check that died is not taken as a pass: the next ask starts it again, and that one dies too
    const died = await preview();
    expect(checks).toBe(2);
    expect(died.json).toMatchObject({
      checkingMergedFile: false,
      blockers: [MERGED_FILE_UNCHECKED],
    });
    // and the one after that runs it to the end
    await vi.waitFor(
      async () =>
        expect((await preview()).json).toMatchObject({ checkingMergedFile: false, blockers: [] }),
      { timeout: 5_000, interval: 200 },
    );
    expect(checks).toBe(3);
    // the merge does not take a dead check for a pass either: it runs its own
    await expect(wf.merge(cr.id, {}, 'vp')).resolves.toMatchObject({ number: 3 });
  },
);

it(
  'keeps only the newest decisions’ merged-file work running when someone flips through several',
  { timeout: 20_000 },
  async () => {
    const { wf } = services;
    vi.restoreAllMocks();
    wf.answerWithinMs = DEADLINE_MS;
    const ws = wf.createWorkspace('Flips', '', { members: { ana: 'owner', vp: 'owner' } });
    const file = await wf.addFile(ws.id, 'Four.xlsx', await makeXlsx({ S: [[1, 2]] }), 'ana');
    // both change A1: the second has a conflict to decide
    const crs = [];
    for (const input of ['10', '20']) {
      const draft = wf.startDraft(file.id, input, 'ana');
      await wf.editDraft(draft.id, [{ kind: 'set', sheet: 'S', addr: 'A1', input }], input, 'ana');
      const made = await wf.openChangeRequest(draft.id, input, '', ['vp'], 'ana');
      wf.review(made.id, 'approved', '', 'vp', wf.draft(made.draftId).headVersionId);
      crs.push(made);
    }
    await wf.merge(crs[0].id, {}, 'vp');
    const cr = crs[1];
    const [conflict] = (await wf.computeMerge(cr.id, {})).conflicts;
    expect(conflict).toBeDefined();

    // each self-check takes longer than the page waits, and stops when nobody waits for it
    const run = services.engine.run.bind(services.engine);
    const checks: AbortSignal[] = [];
    vi.spyOn(services.engine, 'run').mockImplementation((async (name: string, args: unknown) => {
      if (name === 'selfCheck') {
        const signal = currentRequest()?.signal;
        if (signal) checks.push(signal);
        await new Promise<void>((resolve, reject) => {
          const done = setTimeout(resolve, SELF_CHECK_MS);
          signal?.addEventListener('abort', () => {
            clearTimeout(done);
            reject(new Error('dropped'));
          });
        });
      }
      return run(name as never, args as never);
    }) as typeof services.engine.run);
    const preview = (value: string) =>
      asked('POST', `/change-requests/${cr.id}/merge-preview`, {
        resolutions: { [conflict.id]: `custom:${value}` },
      });

    for (const value of ['1', '2', '3']) await preview(value);
    // the page itself asks with no decisions: it drops nothing
    await asked('GET', `/change-requests/${cr.id}`);
    expect(checks).toHaveLength(3);
    // the two older sets' work was dropped; the newest goes on
    expect(checks.map((signal) => signal.aborted)).toEqual([true, true, false]);
    // asking about the newest again shares its run, and does not drop it
    await preview('3');
    expect(checks).toHaveLength(3);
    expect(checks[2].aborted).toBe(false);
    await vi.waitFor(
      async () => expect((await preview('3')).json).toMatchObject({ checkingMergedFile: false }),
      { timeout: SELF_CHECK_MS * 2, interval: 200 },
    );
  },
);

it(
  'never cancels a merge in flight when a newer preview asks with other decisions',
  { timeout: 20_000 },
  async () => {
    const { wf } = services;
    vi.restoreAllMocks();
    wf.answerWithinMs = DEADLINE_MS;
    const ws = wf.createWorkspace('In flight', '', { members: { ana: 'owner', vp: 'owner' } });
    const file = await wf.addFile(ws.id, 'Five.xlsx', await makeXlsx({ S: [[1, 2]] }), 'ana');
    const crs = [];
    for (const input of ['10', '20']) {
      const draft = wf.startDraft(file.id, input, 'ana');
      await wf.editDraft(draft.id, [{ kind: 'set', sheet: 'S', addr: 'A1', input }], input, 'ana');
      const made = await wf.openChangeRequest(draft.id, input, '', ['vp'], 'ana');
      wf.review(made.id, 'approved', '', 'vp', wf.draft(made.draftId).headVersionId);
      crs.push(made);
    }
    await wf.merge(crs[0].id, {}, 'vp');
    const cr = crs[1];
    const [conflict] = (await wf.computeMerge(cr.id, {})).conflicts;
    const decide = (value: string) => ({ [conflict.id]: `custom:${value}` });

    // every self-check is held until let go, and stops if what waits for it is cancelled
    const run = services.engine.run.bind(services.engine);
    const gate = new Gate();
    const { held, letGo } = gate;
    const dropped: boolean[] = [];
    vi.spyOn(services.engine, 'run').mockImplementation((async (name: string, args: unknown) => {
      if (name === 'selfCheck') {
        const signal = currentRequest()?.signal;
        await Promise.race([
          held,
          new Promise<never>((_, reject) =>
            signal?.addEventListener('abort', () => {
              dropped.push(true);
              reject(new Error('dropped'));
            }),
          ),
        ]);
      }
      return run(name as never, args as never);
    }) as typeof services.engine.run);

    // the page shows decision 7, and the merge goes ahead with it, sharing the page's work
    await asked('POST', `/change-requests/${cr.id}/merge-preview`, { resolutions: decide('7') });
    const shownIds = {
      mainVersionId: wf.file(file.id).mainVersionId,
      draftVersionId: wf.draft(cr.draftId).headVersionId,
    };
    const merging = ana.call('POST', `/change-requests/${cr.id}/merge`, {
      json: { resolutions: decide('7'), ...shownIds },
    });
    await new Promise((resolve) => setTimeout(resolve, 100));
    // meanwhile, in another tab, someone previews decision 8: the newest decisions now
    await asked('POST', `/change-requests/${cr.id}/merge-preview`, { resolutions: decide('8') });
    letGo();
    const merged = await merging;
    expect(merged.status, JSON.stringify(merged.json)).toBe(200);
    expect(wf.cr(cr.id).status).toBe('merged');
    // what was merged is the merge's decision, not the newer preview's
    const decisions = JSON.parse(services.db.merges.succeeded(cr.id)?.decisions ?? '[]') as {
      choice: string;
    }[];
    expect(decisions.map((d) => d.choice)).toEqual(['custom:7']);
    expect(dropped).toEqual([]);
  },
);

it(
  'lets two people deciding at once each have their own preview checked',
  { timeout: 20_000 },
  async () => {
    const { wf } = services;
    vi.restoreAllMocks();
    wf.answerWithinMs = DEADLINE_MS;
    services.db.users.insertAccount({
      id: 'bo',
      name: 'Bo Owner',
      title: '',
      team: '',
      initials: 'B',
      color: '#000',
      email: 'bo@example.com',
      role: 'member',
      passwordHash: await services.identity.passwords.hash('a long password'),
    });
    const bo = new ApiClient(server);
    await bo.call('POST', '/auth/sign-in', {
      json: { email: 'bo@example.com', password: 'a long password' },
    });
    const ws = wf.createWorkspace('Together', '', {
      members: { ana: 'owner', vp: 'owner', bo: 'owner' },
    });
    const file = await wf.addFile(ws.id, 'Six.xlsx', await makeXlsx({ S: [[1, 2]] }), 'ana');
    const crs = [];
    for (const input of ['10', '20']) {
      const draft = wf.startDraft(file.id, input, 'ana');
      await wf.editDraft(draft.id, [{ kind: 'set', sheet: 'S', addr: 'A1', input }], input, 'ana');
      const made = await wf.openChangeRequest(draft.id, input, '', ['vp'], 'ana');
      wf.review(made.id, 'approved', '', 'vp', wf.draft(made.draftId).headVersionId);
      crs.push(made);
    }
    await wf.merge(crs[0].id, {}, 'vp');
    const cr = crs[1];
    const [conflict] = (await wf.computeMerge(cr.id, {})).conflicts;

    // each self-check takes longer than the page waits, and stops when nobody waits for it
    const run = services.engine.run.bind(services.engine);
    const checks: AbortSignal[] = [];
    vi.spyOn(services.engine, 'run').mockImplementation((async (name: string, args: unknown) => {
      if (name === 'selfCheck') {
        const signal = currentRequest()?.signal;
        if (signal) checks.push(signal);
        await new Promise<void>((resolve, reject) => {
          const done = setTimeout(resolve, SELF_CHECK_MS);
          signal?.addEventListener('abort', () => {
            clearTimeout(done);
            reject(new Error('dropped'));
          });
        });
      }
      return run(name as never, args as never);
    }) as typeof services.engine.run);
    const preview = (who: ApiClient, value: string) =>
      who.call('POST', `/change-requests/${cr.id}/merge-preview`, {
        json: { resolutions: { [conflict.id]: `custom:${value}` } },
      });

    // Ana and Bo each decide differently, at the same moment
    const [first, second] = await Promise.all([preview(ana, '11'), preview(bo, '22')]);
    expect([first.status, second.status]).toEqual([200, 200]);
    expect(checks).toHaveLength(2);
    // neither one's check is dropped for the other's
    expect(checks.map((signal) => signal.aborted)).toEqual([false, false]);
    // and each finds their own answer ready
    for (const [who, value] of [
      [ana, '11'],
      [bo, '22'],
    ] as const)
      await vi.waitFor(
        async () =>
          expect((await preview(who, value)).json).toMatchObject({
            checkingMergedFile: false,
            blockers: [],
          }),
        { timeout: SELF_CHECK_MS * 2, interval: 200 },
      );
    expect(checks.map((signal) => signal.aborted)).toEqual([false, false]);
  },
);
