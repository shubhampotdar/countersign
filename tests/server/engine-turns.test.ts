/**
 * Whose turn engine work takes, as the API asks for it: each route names the workspace what it
 * reads is in, so the pool shares its workers between workspaces before people (engine-pool.test.ts
 * shows the sharing), and how often one person may ask for comparisons, a file the engine had to
 * read again counting as more than one.
 */
import { afterAll, beforeAll, describe, expect, it, vi } from 'vitest';
import { currentRequest } from '../../src/server/work/request-context';
import { COMPARISONS_PER_PERSON, PARSES_PER_PERSON } from '../../src/shared/api/versions';
import { makeXlsx } from '../helpers';
import {
  ApiClient,
  openTestServices,
  PATIENT_TEST_MS,
  startTestServer,
  type TestServer,
  type TestServices,
} from './harness';

let s: TestServices;
let server: TestServer;
let ws = 0;
let other = 0;
const as: Record<string, ApiClient> = {};
let v = { a: 0, b: 0, file: 0, cr: 0, c: 0, d: 0 };

beforeAll(async () => {
  s = openTestServices();
  server = await startTestServer(s);
  const hash = await s.identity.passwords.hash('a long password');
  for (const id of ['ana', 'ben', 'cy']) {
    s.db.users.insertAccount({
      id,
      name: id,
      title: '',
      team: '',
      initials: id[0].toUpperCase(),
      color: '#000',
      email: `${id}@example.com`,
      role: 'member',
      passwordHash: hash,
    });
    as[id] = new ApiClient(server);
    await as[id].call('POST', '/auth/sign-in', {
      json: { email: `${id}@example.com`, password: 'a long password' },
    });
  }
  ws = s.wf.createWorkspace('Deals', '', { members: { ana: 'owner', ben: 'editor' } }).id;
  other = s.wf.createWorkspace('Other', '', { members: { cy: 'owner' } }).id;
  // different files in each, so no answer is shared between them
  const pair = async (workspace: number, who: string, rent: number) => {
    const file = await s.wf.addFile(
      workspace,
      'Rent.xlsx',
      await makeXlsx({ S: [['Rent', rent]] }),
      who,
    );
    const draft = s.wf.startDraft(file.id, 'd', who);
    await s.wf.editDraft(
      draft.id,
      [{ kind: 'set', sheet: 'S', addr: 'B1', input: '120' }],
      'v',
      who,
    );
    return { file, draft };
  };
  const first = await pair(ws, 'ana', 100);
  const cr = await s.wf.openChangeRequest(first.draft.id, 'Rent up', '', [], 'ana');
  const second = await pair(other, 'cy', 200);
  v = {
    a: first.file.mainVersionId,
    b: s.wf.draft(first.draft.id).headVersionId,
    file: first.file.id,
    cr: cr.id,
    c: second.file.mainVersionId,
    d: s.wf.draft(second.draft.id).headVersionId,
  };
}, PATIENT_TEST_MS);

afterAll(async () => {
  await server.close();
  s.close();
}, PATIENT_TEST_MS);

/** Forget every answer and file read, so the next ask makes the engine work. */
function forget(): void {
  (s.wf.results as unknown as { cache: { clear(): void } }).cache.clear();
  (
    s.wf.engine as unknown as { ctx: { models: { cache: { clear(): void } } } }
  ).ctx.models.cache.clear();
}

describe('engine work asked for through the API', () => {
  it('names the workspace what it reads is in, so turns go to workspaces before people', async () => {
    const seen: Array<{ person?: string; workspace?: string }> = [];
    const run = s.wf.engine.run.bind(s.wf.engine);
    const spy = vi.spyOn(s.wf.engine, 'run').mockImplementation(((name: never, args: never) => {
      const request = currentRequest();
      seen.push({ person: request?.person(), workspace: request?.workspace });
      return run(name, args);
    }) as typeof s.wf.engine.run);
    try {
      forget();
      const asks = [
        as.ana.call('GET', `/versions/${v.a}/compare/${v.b}`),
        as.ana.call('GET', `/change-requests/${v.cr}/diff`),
        as.ana.call('GET', `/files/${v.file}/since/${v.a}`),
        as.cy.call('GET', `/versions/${v.c}/compare/${v.d}`),
      ];
      for (const reply of await Promise.all(asks))
        expect(reply.status, JSON.stringify(reply.json).slice(0, 200)).toBe(200);
      expect(seen.length).toBeGreaterThan(0);
      // every task for ana in her workspace, every one for cy in his
      const workspaces = (person: string) => [
        ...new Set(seen.filter((x) => x.person === person).map((x) => x.workspace)),
      ];
      expect(workspaces('user:ana')).toEqual([String(ws)]);
      expect(workspaces('user:cy')).toEqual([String(other)]);
    } finally {
      spy.mockRestore();
    }
  });

  it('never refuses someone opening new comparisons as fast as they can, each reading two files again', async () => {
    // thirty comparisons the engine has kept nothing of, one after another: sixty files read again
    for (let i = 0; i < 30; i++) {
      forget();
      const reply = await as.ben.call('GET', `/versions/${v.a}/compare/${v.b}`);
      expect(reply.status, JSON.stringify(reply.json).slice(0, 200)).toBe(200);
    }
  });

  it('limits how often one person asks for comparisons, and how many files they have read again', async () => {
    // ben asked for thirty already: the rest of the minute’s comparisons, then a refusal
    let answered = 30;
    let refused: { status: number; retryAfter: string | null } | undefined;
    for (let i = 0; i < COMPARISONS_PER_PERSON.max && !refused; i++) {
      const reply = await as.ben.call('GET', `/versions/${v.a}/compare/${v.b}`);
      if (reply.status === 200) answered++;
      else refused = { status: reply.status, retryAfter: reply.headers.get('retry-after') };
    }
    expect(refused).toEqual({ status: 429, retryAfter: expect.stringMatching(/^\d+$/) });
    expect(answered).toBe(COMPARISONS_PER_PERSON.max);
    // someone else asks as before
    expect((await as.cy.call('GET', `/versions/${v.c}/compare/${v.d}`)).status).toBe(200);
    // once someone has had as many files read again as a minute allows, their reads wait
    s.identity.limits.parses.charge('user:cy', PARSES_PER_PERSON.max);
    const spent = await as.cy.call('GET', `/versions/${v.c}/compare/${v.d}`);
    expect(spent.status).toBe(429);
    expect(JSON.stringify(spent.json)).toContain('read again');
  });
});
