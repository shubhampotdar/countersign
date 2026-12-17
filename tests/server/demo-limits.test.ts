/**
 * In the demo, visitors share its sample people, so a limit on what one person may ask for is
 * kept for each visitor's address, as the other limits are: one visitor never uses up a sample
 * person's limit for everyone.
 */
import { afterAll, beforeAll, describe, expect, it } from 'vitest';
import { CONFLICT_READS_PER_PERSON } from '../../src/shared/api/change-requests';
import {
  EVIDENCE_PACKS_PER_PERSON,
  EVIDENCE_PAGES_PER_PERSON,
} from '../../src/shared/api/evidence';
import { makeXlsx } from '../helpers';
import {
  addPeople,
  ApiClient,
  openTestServices,
  type Reply,
  startTestServer,
  type TestServer,
  type TestServices,
  PATIENT_TEST_MS,
} from './harness';

let s: TestServices;
let server: TestServer;
let crId = 0;

beforeAll(async () => {
  s = openTestServices({ demo: true });
  addPeople(s, [['ana', 'Ana', 'Analyst']]);
  const ws = s.wf.createWorkspace('Deals', '', { members: { ana: 'owner' } }).id;
  const file = await s.wf.addFile(ws, 'Book.xlsx', await makeXlsx({ S: [[1, 2]] }), 'ana');
  const draft = s.wf.startDraft(file.id, 'd', 'ana');
  await s.wf.editDraft(draft.id, [{ kind: 'set', sheet: 'S', addr: 'A1', input: '3' }], 'd', 'ana');
  crId = (await s.wf.openChangeRequest(draft.id, 'r', '', [], 'ana')).id;
  // behind one proxy, which says each visitor's address
  server = await startTestServer(s, { trustProxy: 1 });
}, PATIENT_TEST_MS);

afterAll(async () => {
  await server.close();
  await s.close();
}, PATIENT_TEST_MS);

/** A demo visitor from one address. */
const visitor = (address: string) => new ApiClient(server, { 'X-Forwarded-For': address });

/** Ask `max` times as one visitor, then once more as them and once as another. */
async function limited(max: number, ask: (who: ApiClient) => Promise<Reply>, n: number) {
  const one = visitor(`10.0.${n}.1`);
  for (let i = 0; i < max; i++) {
    const reply = await ask(one);
    expect(reply.status, `${i}: ${JSON.stringify(reply.json)}`).not.toBe(429);
  }
  expect((await ask(one)).status).toBe(429);
  expect((await ask(visitor(`10.0.${n}.2`))).status).not.toBe(429);
}

describe('what one demo visitor asks for', () => {
  it('counts against their own limit, not the sample person’s', async () => {
    await limited(
      EVIDENCE_PACKS_PER_PERSON.max,
      (who) => who.call('GET', `/change-requests/${crId}/evidence`),
      1,
    );
    await limited(
      EVIDENCE_PAGES_PER_PERSON.max,
      (who) => who.call('GET', `/change-requests/${crId}/evidence/list?section=conflicts&from=0`),
      2,
    );
    await limited(
      CONFLICT_READS_PER_PERSON.max,
      (who) => who.call('GET', `/change-requests/${crId}/conflicts/cell%7CS%7C1%7C1`),
      3,
    );
  });
});
