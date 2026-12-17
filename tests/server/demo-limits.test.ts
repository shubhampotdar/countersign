/**
 * In the demo the limits are kept per network address, not per person: visitors
 * share the sample people, and a demo session costs nothing to make, so the
 * address is the one thing a visitor cannot change for free
 * (docs/configuration.md, "Limits in the demo"). Visitors behind one address
 * share one allowance, whoever each of them is.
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

/** A visitor who has become `userId`, with a draft of their own to save versions of. */
async function visitor(userId: string, workspaceId: number) {
  const client = new ApiClient(server);
  const became = await client.call('POST', '/demo/sign-in', { json: { userId } });
  expect(became.status, JSON.stringify(became.json)).toBe(200);
  const book = await makeXlsx({ Sheet1: [['Rent', 100]] });
  const file = await services.wf.addFile(workspaceId, `${userId}.xlsx`, book, userId);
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
  'shares the allowance for saving versions among the visitors at one address',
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
    // the visitor who is Ben, at the same address, has saved nothing and is refused too
    const refused = await asBen();
    expect(refused.status).toBe(429);
    expect(refused.json).toMatchObject({
      error: expect.stringContaining('Too many versions saved'),
    });
    expect(refused.headers.get('retry-after')).toMatch(/^\d+$/);
  },
  PATIENT_TEST_MS,
);
