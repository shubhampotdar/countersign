/**
 * In the demo the limits are kept per network address and the sample person a visitor chose
 * there: visitors share the sample people, and a demo session costs nothing to make, so the
 * address is what a visitor cannot change for free (docs/configuration.md, "Limits in the demo").
 * People switched between at one address are each counted as themselves; a fresh session as the
 * same person shares that person's count there; a visitor who chose nobody is counted by address.
 */
import { afterAll, beforeAll, expect, it } from 'vitest';
import { makeXlsx } from '../helpers';
import {
  addPeople,
  ApiClient,
  openTestServices,
  PATIENT_TEST_MS,
  startTestServer,
  type TestServer,
  type TestServices,
} from './harness';

let services: TestServices;
let server: TestServer;

beforeAll(async () => {
  services = openTestServices({ demo: true });
  addPeople(services, [
    ['ana', 'Ana', 'Analyst'],
    ['ben', 'Ben', 'Broker'],
  ]);
  server = await startTestServer(services);
}, PATIENT_TEST_MS);

afterAll(async () => {
  await server.close();
  await services.close();
}, PATIENT_TEST_MS);

/** Visitors made so far: each one's file has a name of its own. */
let visitors = 0;

/** A visitor who has become `userId`, with a draft of their own to save versions of. */
async function visitor(userId: string, workspaceId: number) {
  const client = new ApiClient(server);
  const became = await client.call('POST', '/demo/sign-in', { json: { userId } });
  expect(became.status, JSON.stringify(became.json)).toBe(200);
  const book = await makeXlsx({ Sheet1: [['Rent', 100]] });
  const file = await services.wf.addFile(workspaceId, `${userId} ${++visitors}.xlsx`, book, userId);
  const draft = services.wf.startDraft(file.id, 'Rent', userId);
  let n = 0;
  return () =>
    client.call('POST', `/drafts/${draft.id}/edits`, {
      json: {
        edits: [{ kind: 'set', sheet: 'Sheet1', addr: 'B1', input: String(++n) }],
        message: '',
        headVersionId: services.wf.draft(draft.id).headVersionId,
      },
    });
}

it(
  'keeps an allowance for each sample person at one address, however many sessions become them',
  async () => {
    const ws = services.wf.createWorkspace('Deals', '', {
      members: { ana: 'owner', ben: 'owner' },
    });
    const asAna = await visitor('ana', ws.id);
    const asBen = await visitor('ben', ws.id);
    // the visitor who is Ana saves until refused
    let saved = 0;
    for (;;) {
      const reply = await asAna();
      if (reply.status !== 200) {
        expect(reply.status).toBe(429);
        break;
      }
      saved++;
    }
    expect(saved).toBe(30);
    // the visitor who is Ben, at the same address, has an allowance of his own
    expect((await asBen()).status).toBe(200);
    // a fresh session as Ana, at the same address, is still Ana there: refused
    const again = await visitor('ana', ws.id);
    const refused = await again();
    expect(refused.status).toBe(429);
    expect(refused.json).toMatchObject({
      error: expect.stringContaining('Too many versions saved'),
    });
    expect(refused.headers.get('retry-after')).toMatch(/^\d+$/);
  },
  PATIENT_TEST_MS,
);

it('counts a visitor who chose nobody by their address, apart from the people chosen there', async () => {
  const ws = services.wf.createWorkspace('Samples', '', {
    members: { ana: 'owner', ben: 'owner' },
  });
  const file = await services.wf.addFile(
    ws.id,
    'Rent.xlsx',
    await makeXlsx({ S: [['Rent', 1]] }),
    'ana',
  );
  const draft = services.wf.startDraft(file.id, 'd', 'ana');
  await services.wf.editDraft(
    draft.id,
    [{ kind: 'set', sheet: 'S', addr: 'B1', input: '2' }],
    'v',
    'ana',
  );
  const path = `/versions/${file.mainVersionId}/compare/${services.wf.draft(draft.id).headVersionId}`;
  const ana = new ApiClient(server);
  expect((await ana.call('POST', '/demo/sign-in', { json: { userId: 'ana' } })).status).toBe(200);
  const nobody = new ApiClient(server);
  // the visitor who chose nobody uses up this address's comparisons
  const limit = services.identity.limits.comparisons;
  expect(() => {
    for (;;) limit.take('127.0.0.1');
  }).toThrow('Too many comparisons');
  expect((await nobody.call('GET', path)).status).toBe(429);
  // Ana, chosen at the same address, is counted as herself
  expect((await ana.call('GET', path)).status).toBe(200);
});
