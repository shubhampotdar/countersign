/**
 * Comments and reviews drive notifications and webhooks, so one person may post only so
 * many of each in a while: past that, 429 and when to try again; others are not held up.
 */
import { afterAll, beforeAll, expect, it } from 'vitest';
import { COMMENTS_PER_PERSON, REVIEWS_PER_PERSON } from '../../src/shared/api/change-requests';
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
let ana: ApiClient;
let workspaceId = 0;

async function ok<T>(method: string, url: string, json?: unknown): Promise<T> {
  const reply = await ana.call(method, url, { json });
  expect(reply.status, `${method} ${url}: ${JSON.stringify(reply.json)}`).toBe(200);
  return reply.json as T;
}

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
  ana = new ApiClient(server);
  await ok('POST', '/auth/sign-in', { email: 'ana@example.com', password: 'a long password' });
  workspaceId = services.wf.createWorkspace('Deals', '', { members: { ana: 'owner' } }).id;
}, PATIENT_TEST_MS);

afterAll(async () => {
  await server.close();
  services.close();
}, PATIENT_TEST_MS);

it('lets one person post only so many comments in a while', async () => {
  const file = await services.wf.addFile(
    workspaceId,
    'Book.xlsx',
    await makeXlsx({ S: [[1]] }),
    'ana',
  );
  const draft = services.wf.startDraft(file.id, 'edit', 'ana');
  await services.wf.editDraft(
    draft.id,
    [{ kind: 'set', sheet: 'S', addr: 'A1', input: '2' }],
    'e',
    'ana',
  );
  const cr = await services.wf.openChangeRequest(draft.id, 'edit', '', [], 'ana');
  const post = (body: string) =>
    ana.call('POST', `/change-requests/${cr.id}/comments`, { json: { body } });

  for (let i = 0; i < COMMENTS_PER_PERSON.max; i++)
    expect((await post(`note ${i}`)).status).toBe(200);
  const refused = await post('one too many');
  expect(refused.status).toBe(429);
  expect((refused.json as { error: string }).error).toMatch(/Too many comments/);
  const wait = Number(refused.headers.get('retry-after'));
  expect(wait).toBeGreaterThan(0);
  expect(wait).toBeLessThanOrEqual(COMMENTS_PER_PERSON.minutes * 60);
  // the refused comment was not stored
  expect(services.db.comments.ofChangeRequest(cr.id)).toHaveLength(COMMENTS_PER_PERSON.max);
});

it('lets one person review only so many times in a while', async () => {
  services.db.users.insertAccount({
    id: 'ben',
    name: 'Ben Reviewer',
    title: '',
    team: '',
    initials: 'B',
    color: '#000',
    email: 'ben@example.com',
    role: 'member',
    passwordHash: await services.identity.passwords.hash('a long password'),
  });
  services.db.members.put(workspaceId, 'ben', 'reviewer');
  const ben = new ApiClient(server);
  await ben.call('POST', '/auth/sign-in', {
    json: { email: 'ben@example.com', password: 'a long password' },
  });
  const file = await services.wf.addFile(
    workspaceId,
    'Two.xlsx',
    await makeXlsx({ S: [[1]] }),
    'ana',
  );
  const draft = services.wf.startDraft(file.id, 'edit', 'ana');
  await services.wf.editDraft(
    draft.id,
    [{ kind: 'set', sheet: 'S', addr: 'A1', input: '2' }],
    'e',
    'ana',
  );
  const cr = await services.wf.openChangeRequest(draft.id, 'edit', '', [], 'ana');
  const versionId = services.wf.draft(draft.id).headVersionId;
  const review = (i: number) =>
    ben.call('POST', `/change-requests/${cr.id}/reviews`, {
      json: { state: 'changes_requested', body: `one more thing ${i}`, versionId },
    });
  for (let i = 0; i < REVIEWS_PER_PERSON.max; i++) {
    const reply = await review(i);
    expect(reply.status, JSON.stringify(reply.json)).toBe(200);
  }
  const refused = await review(REVIEWS_PER_PERSON.max);
  expect(refused.status).toBe(429);
  expect((refused.json as { error: string }).error).toMatch(/Too many reviews/);
  const wait = Number(refused.headers.get('retry-after'));
  expect(wait).toBeGreaterThan(0);
  expect(wait).toBeLessThanOrEqual(REVIEWS_PER_PERSON.minutes * 60);
  expect(services.db.reviews.ofChangeRequest(cr.id)).toHaveLength(REVIEWS_PER_PERSON.max);
});
