/**
 * How a sheet's rows were matched between two versions (the engine's `rowMatching`) reaches the
 * page through every comparison the server answers: a change request's diff and two versions
 * compared.
 */
import { afterAll, beforeAll, expect, it } from 'vitest';
import { makeXlsx } from '../helpers';
import {
  ApiClient,
  openTestServices,
  startTestServer,
  type TestServer,
  type TestServices,
  PATIENT_TEST_MS,
} from './harness';

let s: TestServices;
let server: TestServer;
let ana: ApiClient;

beforeAll(async () => {
  s = openTestServices();
  server = await startTestServer(s);
  s.db.users.insertAccount({
    id: 'ana',
    name: 'Ana',
    title: '',
    team: '',
    initials: 'A',
    color: '#000',
    email: 'ana@example.com',
    role: 'member',
    passwordHash: await s.identity.passwords.hash('a long password'),
  });
  ana = new ApiClient(server);
  await ana.call('POST', '/auth/sign-in', {
    json: { email: 'ana@example.com', password: 'a long password' },
  });
}, PATIENT_TEST_MS);

afterAll(async () => {
  await server.close();
  await s.close();
}, PATIENT_TEST_MS);

interface SheetDiff {
  rowMatching?: { by: string; uncertain: number[]; keyable: unknown[]; keyNotUsed: unknown };
}

it('carries how rows were matched, on the request’s diff and on two versions compared', async () => {
  const ws = s.wf.createWorkspace('W', '', { members: { ana: 'owner' } }).id;
  const rows = Array.from({ length: 20 }, (_, r) => [`Tenant ${r + 1}`, 1000 + r]);
  const file = await s.wf.addFile(ws, 'Rent roll.xlsx', await makeXlsx({ S: rows }), 'ana');
  const draft = s.wf.startDraft(file.id, 'd', 'ana');
  await s.wf.editDraft(draft.id, [{ kind: 'set', sheet: 'S', addr: 'B3', input: '5' }], 'e', 'ana');
  const cr = await s.wf.openChangeRequest(draft.id, 'Rent', '', [], 'ana');
  const diff = await ana.call('GET', `/change-requests/${cr.id}/diff`);
  expect(diff.status).toBe(200);
  const shown = (diff.json as { diff: { sheets: SheetDiff[] } }).diff.sheets[0];
  // with the columns that could say which row is which, and no key chosen, so none refused
  expect(shown.rowMatching).toMatchObject({ by: 'content', uncertain: [], keyNotUsed: null });
  expect(shown.rowMatching?.keyable.length).toBeGreaterThan(0);
  const compared = await ana.call(
    'GET',
    `/versions/${file.mainVersionId}/compare/${s.wf.draft(draft.id).headVersionId}`,
  );
  expect((compared.json as { sheets: SheetDiff[] }).sheets[0].rowMatching).toEqual(
    shown.rowMatching,
  );
});
