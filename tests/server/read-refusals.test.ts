/**
 * A read never fails because an act would be refused. For a change request
 * the engine cannot work on (over the merge budget, over a limit on files
 * lowered since, the engine throwing, a worker stopping, a task out of time),
 * every read that touches the request answers 200 and says what cannot be
 * done; the merge preview and the merge answer the refusal itself.
 *
 * The reads come from the router: each GET route either touches the request
 * (and is asked here, in each state) or is named below as not touching it,
 * so a route is decided on the day it is added.
 */
import { rmSync } from 'node:fs';
import path from 'node:path';
import { afterEach, describe, expect, it, vi } from 'vitest';
import { DEFAULT_LIMITS, type Limits } from '../../src/engine/common/limits';
import { xlsxEngine } from '../../src/engine/xlsx/engine';
import { apiRoutes } from '../../src/server/api/index';
import { loadConfig } from '../../src/server/config';
import type { EngineWork } from '../../src/server/work/engine-work';
import { InlineWork } from '../../src/server/work/inline';
import { ranOutOfTime } from '../../src/server/work/pool';
import { Results } from '../../src/server/workflow/results';
import {
  CHANGES_NOT_CHECKED,
  MERGE_NOT_CHECKED,
  NOT_COMPARED_YET,
} from '../../src/server/workflow/read-refusals';
import type { Refusal } from '../../src/shared/api/records';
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

/** GET routes that do not read a change request, and why. */
const NOT_THE_REQUEST: Record<string, string> = {
  '/admin/audit': 'the instance audit log',
  '/admin/audit/export': 'the instance audit log',
  '/admin/settings': 'instance settings',
  '/admin/users': 'accounts',
  '/admin/workspaces': 'workspaces, counted',
  '/demo-files': 'the demo',
  '/demo-files/:name': 'the demo',
  '/drafts/:id/sample-edit': 'the demo',
  '/idempotency/:key': 'a kept answer',
  '/instance': 'the instance',
  '/me': 'the person',
  '/me/notification-preferences': 'the person',
  '/me/notifications': 'the person',
  '/me/notifications/unread-count': 'the person',
  '/me/sessions': 'the person',
  '/me/tokens': 'the person',
  '/openapi.json': 'the API description',
  '/people': 'people',
  '/workspaces/:id/invitations': 'members',
  '/workspaces/:id/members': 'members',
  '/workspaces/:id/webhooks': 'webhooks',
  '/webhooks/:id/deliveries': 'webhooks',
  '/webhook-deliveries/:id': 'webhooks',
  // a file's own history and its versions, read whole: the file, not the request
  '/files/:id/blame': "Main's history of a cell",
  '/files/:id/row-keys': "a file's settings, read from the database",
  '/files/:id/since/:vid': "Main's history",
  '/versions/:id': 'one version’s details',
  '/versions/:id/view': 'one version, read whole',
  '/versions/:id/download': 'one version, as a file',
  '/versions/:a/compare/:b': 'two versions, compared whole',
  '/versions/:id/sheet-window': 'one version, a window of one sheet',
  '/versions/:id/cell-text': 'one version, one cell of one sheet whole',
  '/versions/:a/trace/:b': 'two versions, formulas followed from one cell',
  '/versions/:a/compare/:b/find': 'two versions, one sheet searched',
  // a Word redline is a file made on asking, like the preview: workbooks have none
  '/change-requests/:id/redline': 'a Word file made on asking',
  // one conflict whole is worked out as the preview works it out, and refused as it is
  '/change-requests/:id/conflicts/:conflictId': 'one conflict, as the preview has it',
};

/** Every GET route's path, outside the demo and in it. */
const GETS = new Set<string>();
for (const demo of [false, true]) {
  const s = openTestServices({ demo });
  for (const r of apiRoutes({ ...s, examplesDir: 'examples', maxUploadBytes: 1, version: '0' }))
    if (r.endpoint.method === 'GET') GETS.add(r.endpoint.path);
  await s.close();
}
const READS = [...GETS].filter((p) => !(p in NOT_THE_REQUEST)).toSorted();

/** What a state is expected to say on the page. */
interface State {
  name: string;
  /** puts the engine in this state; called after the request is built */
  install(s: TestServices): EngineWork;
  merge: Refusal['kind'];
  /** null: comparing the draft is within the limits and still shows */
  changes: Refusal['kind'] | null;
  /** what the preview and the merge answer */
  refusedWith: number;
  /** why the draft cannot be given a new version in this state, if it cannot */
  noNewVersion?: string;
}

/** A fresh engine on the same files, as after a restart, with these limits. */
function restarted(s: TestServices, limits: Limits = DEFAULT_LIMITS): EngineWork {
  return new InlineWork({
    blobDir: path.join(s.root, 'blobs'),
    limits,
    modelCacheBytes: 64 << 20,
    demo: false,
  });
}

/** Engine work that fails each task as `fail` says, else runs on `engine`. */
function failing(engine: EngineWork, fail: () => never): EngineWork {
  return {
    run: () => Promise.resolve().then(fail),
    ready: () => engine.ready(),
    close: () => engine.close(),
    destroy: () => engine.destroy(),
  };
}

const STATES: State[] = [
  {
    name: 'over the merge budget',
    // the server's own setting, as an operator sets it: a budget of 2 rather than 300,000 cells built
    install: (s) =>
      restarted(s, loadConfig({ COUNTERSIGN_LIMIT_MERGE_CELLS: '2' }, '/srv/countersign').limits),
    merge: 'too_large',
    changes: null,
    refusedWith: 413,
  },
  {
    name: 'over a limit on files lowered since',
    install: (s) => restarted(s, { ...DEFAULT_LIMITS, cells: 1 }),
    merge: 'too_large',
    changes: 'too_large',
    refusedWith: 413,
  },
  {
    name: 'the engine throws',
    install: (s) => {
      // reading any workbook fails: every task the request needs meets it
      vi.spyOn(xlsxEngine, 'parse').mockRejectedValue(new TypeError('a bug in the reader'));
      return restarted(s);
    },
    merge: 'not_checked',
    changes: 'not_checked',
    refusedWith: 500,
  },
  {
    name: 'a worker dies',
    install: (s) =>
      failing(restarted(s), () => {
        throw new Error('Terminating worker thread');
      }),
    merge: 'not_checked',
    changes: 'not_checked',
    refusedWith: 500,
  },
  {
    name: 'a stored file is missing',
    install: (s) => {
      // the draft's newest version, gone from the file store (a disk restored without it)
      const [open] = s.db.changeRequests.openIds();
      const head = s.wf.version(s.wf.draft(s.wf.cr(open).draftId).headVersionId).blob;
      rmSync(path.join(s.root, 'blobs', head.slice(0, 2), head.slice(2)));
      return restarted(s);
    },
    merge: 'not_checked',
    changes: 'not_checked',
    refusedWith: 500,
    noNewVersion: 'an edit starts from the newest version, which is gone',
  },
  {
    name: 'the engine runs out of time',
    install: (s) =>
      failing(restarted(s), () => {
        throw ranOutOfTime(1);
      }),
    // the machine, not the file: said apart from a limit, and tried again when asked for
    merge: 'timed_out',
    changes: 'timed_out',
    refusedWith: 503,
  },
];

/** What Ask again and every act start again: work that stopped, or ran out of time. */
const TRIED_AGAIN: ReadonlySet<Refusal['kind']> = new Set(['not_checked', 'timed_out']);

let services: TestServices | undefined;
let server: TestServer | undefined;

afterEach(async () => {
  vi.restoreAllMocks();
  await server?.close();
  await services?.close();
  services = undefined;
  server = undefined;
}, PATIENT_TEST_MS);

/** A request whose draft is behind Main, with a key output, an impact rule and a comment. */
async function built() {
  services = openTestServices();
  server = await startTestServer(services);
  const s = services;
  s.db.users.insertAccount({
    id: 'ana',
    name: 'Ana Owner',
    title: '',
    team: '',
    initials: 'A',
    color: '#000',
    email: 'ana@example.com',
    role: 'member',
    passwordHash: await s.identity.passwords.hash('a long password'),
  });
  addPeople(s, [['vp', 'Vera', 'VP']]);
  const ana = new ApiClient(server);
  await ana.call('POST', '/auth/sign-in', {
    json: { email: 'ana@example.com', password: 'a long password' },
  });
  const { wf } = s;
  const ws = wf.createWorkspace('Deals', '', { members: { ana: 'owner', vp: 'owner' } });
  wf.updateWorkspaceSettings(ws.id, { impactBps: 50, impactApprover: 'vp' });
  const book = await makeXlsx({ S: [[1, 2, 3]] });
  const file = await wf.addFile(ws.id, 'Book.xlsx', book, 'ana');
  const output = await wf.addKeyOutput(file.id, { sheet: 'S', r: 0, c: 2, label: 'Total' }, 'ana');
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
  // Main moves: the second request's merge is a real one
  await wf.merge(crs[0].id, {}, 'vp');
  const cr = wf.cr(crs[1].id);
  const comment = await wf.addComment(cr.id, 'A question', null, null, 'ana');
  const ids: Record<string, number> = {
    '/change-requests/': cr.id,
    '/drafts/': cr.draftId,
    '/files/': file.id,
    '/workspaces/': ws.id,
    '/comments/': comment.id,
    '/key-outputs/': output.id,
  };
  // a read that is asked by name: the list every pack has
  const QUERIES: Record<string, string> = {
    '/change-requests/:id/evidence/list': '?section=whatChanged.items',
  };
  const urlOf = (pattern: string): string => {
    const prefix = Object.keys(ids).find((p) => pattern.startsWith(p));
    const url = prefix ? pattern.replace(':id', String(ids[prefix])) : pattern;
    return url + (QUERIES[pattern] ?? '');
  };
  return { s, ana, cr, urlOf };
}

/** The engine in a state from here on, with nothing kept from before, as after a restart. */
function enter(s: TestServices, state: State): void {
  const engine = state.install(s);
  vi.spyOn(s.engine, 'run').mockImplementation(((name, args) =>
    engine.run(name, args)) as EngineWork['run']);
  const results = new Results(s.engine, 64 << 20);
  const wf = s.wf as unknown as { results: Results; core: { results: Results } };
  wf.results = results;
  wf.core.results = results;
}

describe('the reads of a change request the engine cannot work on', () => {
  it('cover every GET route, or name it as not reading a request', () => {
    expect(READS).toEqual([
      '/bootstrap',
      '/change-requests',
      '/change-requests/:id',
      '/change-requests/:id/diff',
      '/change-requests/:id/evidence',
      '/change-requests/:id/evidence/list',
      '/change-requests/:id/threads',
      '/change-requests/:id/timeline',
      '/comments/:id/replies',
      '/drafts/:id',
      '/drafts/:id/versions',
      '/files/:id',
      '/files/:id/drafts',
      '/files/:id/versions',
      '/workspaces',
      '/workspaces/:id',
      '/workspaces/:id/change-requests',
      '/workspaces/:id/files',
    ]);
  });

  for (const state of STATES)
    it(`answer when ${state.name}, saying so; the preview and the merge refuse`, async () => {
      const { s, ana, cr, urlOf } = await built();
      enter(s, state);

      for (const pattern of READS) {
        const reply = await ana.call('GET', urlOf(pattern));
        expect(reply.status, `${pattern}: ${JSON.stringify(reply.json)}`).toBe(200);
      }

      // the page: merging is not offered, with what to do instead; the rest is there
      const page = (await ana.call('GET', `/change-requests/${cr.id}`)).json as {
        mergeRefusal: Refusal | null;
        changesRefusal: Refusal | null;
        blockers: string[];
        writerPlan: unknown;
        interactions: unknown;
        merge: { mainMoved: boolean; conflicts: number };
        counts: unknown;
        summary: string;
        threads: unknown[];
        timeline: unknown[];
      };
      expect(page.mergeRefusal?.kind).toBe(state.merge);
      expect(page.blockers[0]).toBe(page.mergeRefusal?.message);
      expect(page.blockers.filter((b) => b === page.mergeRefusal?.message)).toHaveLength(1);
      expect(page).toMatchObject({ writerPlan: null, interactions: null });
      expect(page.merge).toMatchObject({ mainMoved: true, conflicts: 0 });
      expect(page.threads).toHaveLength(1);
      expect(page.timeline.length).toBeGreaterThan(0);
      if (state.merge === 'not_checked') expect(page.mergeRefusal?.message).toBe(MERGE_NOT_CHECKED);
      if (state.name === 'over the merge budget')
        expect(page.mergeRefusal?.message).toMatch(/can still be compared and reviewed/);
      if (state.changes === null) {
        // comparing is within the general limits: the draft's changes still show
        expect(page.changesRefusal).toBeNull();
        expect(page.counts).not.toBeNull();
      } else {
        expect(page.changesRefusal?.kind).toBe(state.changes);
        expect(page.summary).toBe(page.changesRefusal?.message);
        expect(page.counts).toBeNull();
        if (state.changes === 'not_checked') expect(page.summary).toBe(CHANGES_NOT_CHECKED);
      }

      // the Changes view: the diff, or what stopped it
      const diff = (await ana.call('GET', `/change-requests/${cr.id}/diff`)).json as {
        kind: string;
        refusal?: Refusal;
      };
      if (state.changes === null) expect(diff.kind).toBe('xlsx');
      else expect(diff).toMatchObject({ kind: 'refused', refusal: { kind: state.changes } });

      // the list entry says the comparison could not be made, rather than failing the list
      const listed = (await ana.call('GET', '/change-requests')).json as {
        items: Array<{ id: number; diff: { refusal: Refusal | null } }>;
      };
      const entry = listed.items.find((i) => i.id === cr.id);
      if (state.changes === null) expect(entry?.diff.refusal).toBeNull();
      else expect(entry?.diff.refusal?.kind).toBe(state.changes);

      // the acts answer the refusal itself
      const preview = await ana.call('POST', `/change-requests/${cr.id}/merge-preview`, {
        json: { resolutions: {} },
      });
      expect(preview.status).toBe(state.refusedWith);
      const conflict = await ana.call(
        'GET',
        `/change-requests/${cr.id}/conflicts/${encodeURIComponent('cell|S|1|2')}`,
      );
      expect(conflict.status).toBe(state.refusedWith);
      const merged = await ana.call('POST', `/change-requests/${cr.id}/merge`, {
        json: {
          resolutions: {},
          mainVersionId: s.wf.file(cr.fileId).mainVersionId,
          draftVersionId: s.wf.draft(cr.draftId).headVersionId,
        },
      });
      expect(merged.status).toBe(state.refusedWith);
      if (state.refusedWith === 413) expect(merged.json).toMatchObject({ code: 'too_large' });
      expect(s.wf.cr(cr.id).status).toBe('open');
    });
});

/** Reads that list requests, files or versions: they never wait on engine work. */
const LISTS = [
  '/bootstrap',
  '/change-requests',
  '/drafts/:id/versions',
  '/files/:id/drafts',
  '/files/:id/versions',
  '/workspaces',
  '/workspaces/:id',
  '/workspaces/:id/change-requests',
  '/workspaces/:id/files',
];

describe('a refused read, remembered', () => {
  it('names lists among the reads', () => {
    expect(LISTS.filter((l) => !READS.includes(l))).toEqual([]);
  });

  for (const state of STATES)
    it(`${state.name}: a list starts no engine work, and no read starts it twice`, async () => {
      const { s, ana, cr, urlOf } = await built();
      enter(s, state);
      const calls = (): string[] => vi.mocked(s.engine.run).mock.calls.map((c) => c[0]);

      // a list, even the first time, says what it does not know yet rather than wait
      for (const pattern of LISTS) {
        const before = calls().length;
        const reply = await ana.call('GET', urlOf(pattern));
        expect(reply.status, pattern).toBe(200);
        expect(calls().slice(before), pattern).toEqual([]);
      }
      const entry = async () => {
        const { items } = (await ana.call('GET', '/change-requests')).json as {
          items: Array<{ id: number; diff: { refusal: Refusal | null; counts: unknown } }>;
        };
        const found = items.find((i) => i.id === cr.id);
        if (!found) throw new Error('The request is not listed');
        return found;
      };
      const notYet = (await entry()).diff;
      if (notYet.counts === null) expect(notYet.refusal).toEqual(NOT_COMPARED_YET);

      // every read, asked twice: the second is answered from what the first found
      for (const pattern of READS) {
        await ana.call('GET', urlOf(pattern));
        const before = calls().length;
        const again = await ana.call('GET', urlOf(pattern));
        expect(again.status, pattern).toBe(200);
        // no engine work at all (each task here fails at once, inline: nothing is left running)
        expect(calls().slice(before), pattern).toEqual([]);
      }
      // and a list now says what the request's page found
      const known = (await entry()).diff;
      if (state.changes === null) expect(known.refusal).toBeNull();
      else expect(known.refusal?.kind).toBe(state.changes);

      // Ask again: work that stopped is tried again; a refusal that follows from the files is not
      const before = calls().length;
      const asked = await ana.call('GET', `/change-requests/${cr.id}`, {
        headers: { 'cache-control': 'no-cache' },
      });
      expect(asked.status).toBe(200);
      if (TRIED_AGAIN.has(state.merge)) expect(calls().slice(before)).toContain('merge');
      else expect(calls().slice(before)).toEqual([]);

      // an act is asked for on purpose: it tries stopped work again, as Ask again does
      const acted = calls().length;
      await ana.call('POST', `/change-requests/${cr.id}/merge-preview`, {
        json: { resolutions: {} },
      });
      if (TRIED_AGAIN.has(state.merge)) expect(calls().slice(acted)).toContain('merge');
      else expect(calls().slice(acted)).not.toContain('merge');

      // new inputs are worked on: a version added to the draft
      if (state.noNewVersion) return;
      if (vi.isMockFunction(xlsxEngine.parse)) vi.mocked(xlsxEngine.parse).mockRestore();
      const working = restarted(s);
      vi.mocked(s.engine.run).mockImplementation(((name, args) =>
        working.run(name, args)) as EngineWork['run']);
      await s.wf.editDraft(
        cr.draftId,
        [{ kind: 'set', sheet: 'S', addr: 'C1', input: '4' }],
        'C',
        'ana',
      );
      const engine = state.install(s);
      vi.mocked(s.engine.run).mockImplementation(((name, args) =>
        engine.run(name, args)) as EngineWork['run']);
      const moved = calls().length;
      await ana.call('GET', `/change-requests/${cr.id}`);
      expect(calls().slice(moved)).toContain('merge');
    });
});
