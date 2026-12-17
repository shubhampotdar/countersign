/**
 * A workbook's comparison is drawn a window at a time (`/versions/:id/sheet-window`) and traced
 * cell by cell (`/versions/:a/trace/:b`), so a change request's diff and the since page send no
 * whole workbook: the diff alone. A document's comparison still sends both models, which its
 * page draws from.
 */
import { readFileSync } from 'node:fs';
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
let ws = 0;

beforeAll(async () => {
  s = openTestServices();
  for (const id of ['ana', 'vp'])
    s.db.users.insertAccount({
      id,
      name: id,
      title: '',
      team: '',
      initials: id[0],
      color: '#000',
      email: `${id}@example.com`,
      role: 'member',
      passwordHash: await s.identity.passwords.hash('a long password'),
    });
  ws = s.wf.createWorkspace('W', '', {
    requireChecks: false,
    members: { ana: 'owner', vp: 'owner' },
  }).id;
  server = await startTestServer(s);
  ana = new ApiClient(server);
  await ana.call('POST', '/auth/sign-in', {
    json: { email: 'ana@example.com', password: 'a long password' },
  });
}, PATIENT_TEST_MS);

afterAll(async () => {
  await server.close();
  await s.close();
}, PATIENT_TEST_MS);

/** A file whose draft changed it, as a change request, and the same change merged into Main. */
async function changed(name: string, first: Buffer, next: Buffer) {
  const file = await s.wf.addFile(ws, name, first, 'ana');
  const started = s.wf.version(file.mainVersionId).id;
  const open = s.wf.startDraft(file.id, 'open', 'ana');
  await s.wf.addDraftVersion(open.id, next, 'next', 'ana', 'upload', name);
  const cr = await s.wf.openChangeRequest(open.id, 'Next', '', [], 'ana');
  const merged = s.wf.startDraft(file.id, 'merged', 'ana');
  await s.wf.addDraftVersion(merged.id, next, 'next', 'ana', 'upload', name);
  const done = await s.wf.openChangeRequest(merged.id, 'Merged', '', [], 'ana');
  s.wf.review(done.id, 'approved', '', 'vp', s.wf.draft(merged.id).headVersionId);
  await s.wf.merge(done.id, {}, 'vp');
  return { file, started, cr };
}

async function answers(name: string, first: Buffer, next: Buffer) {
  const { file, started, cr } = await changed(name, first, next);
  const diff = await ana.call('GET', `/change-requests/${cr.id}/diff`);
  const since = await ana.call('GET', `/files/${file.id}/since/${started}`);
  expect(diff.status, JSON.stringify(diff.json)).toBe(200);
  expect(since.status, JSON.stringify(since.json)).toBe(200);
  return {
    diff: diff.json as { kind: string; diff: unknown },
    since: since.json as { diff: unknown },
  };
}

it('sends a workbook’s diff without the two workbooks', async () => {
  const { diff, since } = await answers(
    'Book.xlsx',
    await makeXlsx({ S: [['Rent', 100]] }),
    await makeXlsx({ S: [['Rent', 120]] }),
  );
  expect(diff.kind).toBe('xlsx');
  expect(diff.diff).toBeTruthy();
  expect(diff).not.toHaveProperty('before');
  expect(diff).not.toHaveProperty('after');
  expect(since.diff).toBeTruthy();
  expect(since).not.toHaveProperty('before');
  expect(since).not.toHaveProperty('after');
});

it('sends a document’s diff with both documents', async () => {
  const lease = readFileSync('examples/Office Lease - as sent to tenant.docx');
  const edited = readFileSync('examples/Office Lease - edited.docx');
  const { diff, since } = await answers('Lease.docx', lease, edited);
  expect(diff).toMatchObject({ kind: 'docx', before: { blocks: expect.any(Array) } });
  expect(diff).toHaveProperty('after.blocks');
  expect(since).toHaveProperty('before.blocks');
  expect(since).toHaveProperty('after.blocks');
});

it('gives a version’s details without its contents, as the view gives them', async () => {
  const { file } = await changed(
    'Details.xlsx',
    await makeXlsx({ S: [['Rent', 100]] }),
    await makeXlsx({ S: [['Rent', 120]] }),
  );
  const id = s.wf.file(file.id).mainVersionId;
  const light = await ana.call('GET', `/versions/${id}`);
  expect(light.status, JSON.stringify(light.json)).toBe(200);
  const view = (await ana.call('GET', `/versions/${id}/view`)).json as { version: unknown };
  expect(light.json).toEqual(view.version);
  expect(light.json).not.toHaveProperty('model');
  expect((await ana.call('GET', '/versions/999999')).status).toBe(404);
});
