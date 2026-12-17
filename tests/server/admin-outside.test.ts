/**
 * An instance administrator who is not a member of a workspace reads the
 * instance's audit log, and nothing of the workspace's files: the log and its
 * export carry no words or figures from a file, even for a merge refused over
 * a conflict between two values; the request's page (with its map of what may
 * be done, and why not) and its evidence pack are as missing to them as to
 * anyone outside.
 */
import { afterAll, beforeAll, expect, it } from 'vitest';
import { makeXlsx } from '../helpers';
import {
  ApiClient,
  openTestServices,
  shown,
  startTestServer,
  type TestServer,
  type TestServices,
  PATIENT_TEST_MS,
} from './harness';

/** What only the file holds: none of it may reach the administrator. */
const IN_THE_FILE = ['Zebra-4471', 'Okapi-5582', 'Heron-6693', '4471', '5582', '6693'];

/** A word or figure as a whole token, not part of a longer one such as a hex request id. */
const wholeToken = (word: string): RegExp => new RegExp(`(?<![0-9A-Za-z])${word}(?![0-9A-Za-z])`);

let s: TestServices;
let server: TestServer;
const as: Record<string, ApiClient> = {};
let crId = 0;

/** An error's body without the id of the request it answered. */
const plain = (json: unknown) => ({ ...(json as object), requestId: undefined });

beforeAll(async () => {
  s = openTestServices();
  server = await startTestServer(s);
  const hash = await s.identity.passwords.hash('a long password');
  for (const [id, role] of [
    ['ana', 'member'],
    ['vp', 'member'],
    ['adm', 'admin'],
  ] as const) {
    s.db.users.insertAccount({
      id,
      name: id,
      title: '',
      team: '',
      initials: id[0].toUpperCase(),
      color: '#000',
      email: `${id}@example.com`,
      role,
      passwordHash: hash,
    });
    as[id] = new ApiClient(server);
    await as[id].call('POST', '/auth/sign-in', {
      json: { email: `${id}@example.com`, password: 'a long password' },
    });
  }
  const { wf } = s;
  const ws = wf.createWorkspace('Deals', '', { members: { ana: 'owner', vp: 'owner' } });
  const file = await wf.addFile(
    ws.id,
    'Book.xlsx',
    await makeXlsx({ S: [['Heron-6693', 2]] }),
    'ana',
  );
  // two requests set one cell to two values: the second merge meets a conflict
  const crs = [];
  for (const value of ['Zebra-4471', 'Okapi-5582']) {
    const draft = wf.startDraft(file.id, value, 'ana');
    await wf.editDraft(
      draft.id,
      [{ kind: 'set', sheet: 'S', addr: 'B1', input: value }],
      'e',
      'ana',
    );
    const cr = await wf.openChangeRequest(draft.id, 'A change', '', ['vp'], 'ana');
    wf.review(cr.id, 'approved', '', 'vp', wf.draft(cr.draftId).headVersionId);
    crs.push(cr);
  }
  const first = await as.vp.call('POST', `/change-requests/${crs[0].id}/merge`, {
    json: { resolutions: {}, ...shown.merge(s, crs[0].id) },
  });
  expect(first.status, JSON.stringify(first.json)).toBe(200);
  crId = crs[1].id;
  // asked to merge with the conflict unresolved: refused, and the refusal is on the audit log
  const refused = await as.vp.call('POST', `/change-requests/${crId}/merge`, {
    json: { resolutions: {}, ...shown.merge(s, crId) },
  });
  expect(refused.status, JSON.stringify(refused.json)).toBeGreaterThanOrEqual(400);
}, PATIENT_TEST_MS);

afterAll(async () => {
  await server.close();
  await s.close();
}, PATIENT_TEST_MS);

it('reads the audit log and its export without a word or figure from the file', async () => {
  const log = await as.adm.call('GET', '/admin/audit?limit=200');
  expect(log.status).toBe(200);
  const actions = (log.json as { items: Array<{ action: string }> }).items.map((e) => e.action);
  expect(actions).toContain('merge-refused');
  const exported = await as.adm.call('GET', '/admin/audit/export');
  expect(exported.status).toBe(200);
  // A figure counts only as a whole token: random request ids are hex, so "6693" can turn up
  // inside one ("6cf8e566931ae71c") by chance without anything from the file being there.
  for (const text of [JSON.stringify(log.json), exported.bytes.toString('utf8')])
    for (const word of IN_THE_FILE) expect(text).not.toMatch(wholeToken(word));
});

it('finds the request, its map of what may be done and its evidence pack missing', async () => {
  // what anyone outside is told of a request that does not exist, but for the request's id
  const missing = await as.adm.call('GET', '/change-requests/999999');
  for (const url of [`/change-requests/${crId}`, `/change-requests/${crId}/evidence`]) {
    const reply = await as.adm.call('GET', url);
    expect(reply.status, url).toBe(404);
    if (!url.endsWith('/evidence')) expect(plain(reply.json), url).toEqual(plain(missing.json));
    for (const word of [...IN_THE_FILE, 'refusals', 'access'])
      expect(JSON.stringify(reply.json), url).not.toMatch(wholeToken(word));
  }
  // and a member does get the map, so the check above is of the administrator, not the page
  const member = await as.ana.call('GET', `/change-requests/${crId}`);
  expect(member.status).toBe(200);
  expect(member.json).toMatchObject({ access: { refusals: expect.any(Object) } });
});
