/**
 * One conflict, asked for by someone who cannot read the request. A real
 * conflict id of a request in another workspace answers the same 404, word
 * for word, as a made-up id and as a request that does not exist; and the
 * answer comes from the access check, before any merge is worked out, so
 * neither what it says nor how long it takes tells a real id from another.
 */
import { afterAll, beforeAll, describe, expect, it, vi } from 'vitest';
import { Results } from '../../src/server/workflow/results';
import { makeXlsx } from '../helpers';
import {
  ApiClient,
  openTestServices,
  startTestServer,
  type TestServer,
  type TestServices,
} from './harness';

let s: TestServices;
let server: TestServer;
const people: Record<string, ApiClient> = {};
/** ids of workspace A's requests: one open with conflicts, one merged with them decided */
const request = { open: 0, merged: 0 };
const conflictIds = { open: [] as string[], merged: [] as string[] };

/** The book on one side: two cells its own, one as at the start. */
const sheet = (side: string) => ({ S: [[`${side}a`, `${side}b`, 'same']] });

/** Main and a draft that both changed the same cells, Main's side merged. */
async function conflicted(wsId: number, name: string): Promise<number> {
  const { wf } = s;
  const file = await wf.addFile(wsId, `${name}.xlsx`, await makeXlsx(sheet('base')), 'ana');
  const crs: number[] = [];
  for (const side of ['main-', 'draft-']) {
    const draft = wf.startDraft(file.id, side, 'ana');
    await wf.addDraftVersion(
      draft.id,
      await makeXlsx(sheet(side)),
      side,
      'ana',
      'upload',
      'x.xlsx',
    );
    const cr = await wf.openChangeRequest(draft.id, side, '', [], 'ana');
    wf.review(cr.id, 'approved', '', 'vp', wf.draft(draft.id).headVersionId);
    crs.push(cr.id);
  }
  await wf.merge(crs[0], {}, 'vp');
  return crs[1];
}

/** The engine's results forgotten, as after a restart: the next merge plan is worked out anew. */
function forget(): void {
  const results = new Results(s.engine, 64 << 20);
  const wf = s.wf as unknown as { results: Results; core: { results: Results } };
  wf.results = results;
  wf.core.results = results;
}

beforeAll(async () => {
  s = openTestServices();
  const hash = await s.identity.passwords.hash('a long password');
  for (const id of ['ana', 'vp', 'bob', 'carl'])
    s.db.users.insertAccount({
      id,
      name: id,
      title: '',
      team: '',
      initials: id[0],
      color: '#000',
      email: `${id}@example.com`,
      role: 'member',
      passwordHash: hash,
    });
  const a = s.wf.createWorkspace('A', '', { members: { ana: 'owner', vp: 'owner' } });
  // bob reads in another workspace; carl is signed in and in none
  s.wf.createWorkspace('B', '', { members: { bob: 'owner' } });
  request.open = await conflicted(a.id, 'Open');
  const toMerge = await conflicted(a.id, 'Merged');
  const plan = await s.wf.computeMerge(toMerge);
  await s.wf.merge(
    toMerge,
    Object.fromEntries(plan.conflicts.map((c) => [c.id, c.options[0].key])),
    'vp',
  );
  request.merged = toMerge;
  server = await startTestServer(s);
  for (const id of ['vp', 'bob', 'carl']) {
    people[id] = new ApiClient(server);
    const signedIn = await people[id].call('POST', '/auth/sign-in', {
      json: { email: `${id}@example.com`, password: 'a long password' },
    });
    expect(signedIn.status).toBe(200);
  }
  // the ids are real: someone in workspace A is shown each conflict
  const preview = await people.vp.call('POST', `/change-requests/${request.open}/merge-preview`, {
    json: { resolutions: {} },
  });
  expect(preview.status).toBe(200);
  conflictIds.open = (preview.json as { conflicts: Array<{ id: string }> }).conflicts.map(
    (c) => c.id,
  );
  conflictIds.merged = plan.conflicts.map((c) => c.id);
  expect(conflictIds.open.length).toBeGreaterThan(0);
  expect(conflictIds.merged.length).toBeGreaterThan(0);
  for (const state of ['open', 'merged'] as const)
    for (const id of conflictIds[state]) {
      const shown = await people.vp.call(
        'GET',
        `/change-requests/${request[state]}/conflicts/${encodeURIComponent(id)}`,
      );
      expect(shown.status, `${state} ${id}`).toBe(200);
      expect(shown.json).toMatchObject({ state });
    }
});

afterAll(async () => {
  await server?.close();
  await s?.close();
});

/** What an answer says, without the id every request is given. */
const said = (json: unknown) => {
  const { requestId: _, ...rest } = json as { requestId: string };
  return rest;
};

const conflictUrl = (crId: number, id: string) =>
  `/change-requests/${crId}/conflicts/${encodeURIComponent(id)}`;

describe.each(['bob', 'carl'])('%s, who cannot read workspace A', (who) => {
  for (const state of ['open', 'merged'] as const)
    it(`is answered for a real conflict of the ${state} request as for a made-up one`, async () => {
      const person = people[who];
      // no request at all, by that number: what a request one may not read must look like
      const missing = await person.call('GET', conflictUrl(999_999, conflictIds[state][0]));
      expect(missing.status).toBe(404);
      expect(missing.json).toMatchObject({ code: 'not_found' });

      forget();
      const run = vi.spyOn(s.engine, 'run');
      try {
        for (const id of [...conflictIds[state], 'made-up', 'cell|S|9|9']) {
          const reply = await person.call('GET', conflictUrl(request[state], id));
          expect(reply.status, id).toBe(404);
          expect(said(reply.json), id).toEqual(said(missing.json));
          expect(JSON.stringify(reply.json)).not.toMatch(/conflict|main-|draft-|Open|Merged/i);
        }
        // refused at the door: no merge was worked out to look the id up
        expect(run).not.toHaveBeenCalled();
      } finally {
        run.mockRestore();
      }
    });
});

describe('someone in workspace A', () => {
  it('is told a made-up conflict is not there, after the merge is worked out', async () => {
    forget();
    const run = vi.spyOn(s.engine, 'run');
    try {
      const reply = await people.vp.call('GET', conflictUrl(request.open, 'made-up'));
      expect(reply.status).toBe(404);
      expect(reply.json).toMatchObject({ code: 'not_found', error: /no such conflict/ });
      expect(run.mock.calls.map((c) => c[0])).toContain('merge');
    } finally {
      run.mockRestore();
    }
  });
});
