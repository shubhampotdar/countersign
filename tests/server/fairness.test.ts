/**
 * One person cannot use up what everyone shares: the limits on comparing,
 * uploading and saving versions are per account, so another account behind
 * the same address (an office, a VPN) is not locked out.
 */
import { readFileSync } from 'node:fs';
import path from 'node:path';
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

let services: TestServices;
let server: TestServer;
let admin: ApiClient;
let adminId = '';

beforeAll(async () => {
  services = openTestServices();
  server = await startTestServer(services);
  admin = new ApiClient(server);
  const setup = await admin.call('POST', '/auth/setup', {
    json: { name: 'Ada Admin', email: 'ada@example.com', password: 'correct horse battery' },
  });
  expect(setup.status).toBe(200);
  adminId = services.db.users.byEmail('ada@example.com')?.id ?? '';
}, PATIENT_TEST_MS);

afterAll(async () => {
  await server.close();
  await services.close();
}, PATIENT_TEST_MS);

const real = (file: string) => readFileSync(path.resolve('tests/fixtures/real', file));

function pair(): FormData {
  const data = new FormData();
  for (const name of ['a', 'b'])
    data.append(
      name,
      new Blob([new Uint8Array(real('xlsx/WithThreeCharts.xlsx'))]),
      `${name}.xlsx`,
    );
  return data;
}

it('limits comparing by account, not by the address an account shares', async () => {
  const limit = services.identity.limits.compare;
  // someone else at the same address has used up its allowance
  expect(() => {
    for (;;) limit.take('127.0.0.1');
  }).toThrow('Too many comparisons');
  expect((await admin.call('POST', '/compare', { form: pair() })).status).toBe(200);
  // and their own allowance is theirs
  expect(() => {
    for (;;) limit.take(`user:${adminId}`);
  }).toThrow('Too many comparisons');
  expect((await admin.call('POST', '/compare', { form: pair() })).status).toBe(429);
});

it('limits how often one person saves versions', async () => {
  const ws = services.wf.createWorkspace('Deals', '', { members: { [adminId]: 'owner' } });
  const book = await makeXlsx({ Sheet1: [['Rent', 100]] });
  const file = await services.wf.addFile(ws.id, 'Model.xlsx', book, adminId);
  const draft = services.wf.startDraft(file.id, 'Rent', adminId);
  const edit = (input: string) =>
    admin.call('POST', `/drafts/${draft.id}/edits`, {
      json: {
        edits: [{ kind: 'set', sheet: 'Sheet1', addr: 'B1', input }],
        message: '',
        headVersionId: services.wf.draft(draft.id).headVersionId,
      },
    });
  expect((await edit('101')).status).toBe(200);
  expect(() => {
    for (;;) services.identity.limits.edits.take(`user:${adminId}`);
  }).toThrow('Too many versions saved');
  const refused = await edit('102');
  expect(refused.status).toBe(429);
  expect(refused.headers.get('retry-after')).toMatch(/^\d+$/);
});
