/**
 * Nothing of one workspace reaches someone who works only in another. Two
 * workspaces are seeded with the same kinds of things; every GET route of the
 * API, taken from the route table so a new list cannot be left out, is called
 * as a member of the first, and no answer may carry a row of the second.
 */
import { afterAll, beforeAll, expect, it } from 'vitest';
import { apiRoutes } from '../../src/server/api';
import { createInvitation } from '../../src/server/auth/invitations';
import { makeXlsx } from '../helpers';
import {
  ApiClient,
  openTestServices,
  startTestServer,
  type TestServer,
  type TestServices,
  PATIENT_TEST_MS,
} from './harness';

/** In every name and text of the other workspace's things. */
const OTHER = 'OTHERSIDE';

let services: TestServices;
let server: TestServer;
let ana: ApiClient;
let otherWorkspace = 0;
const ids: Record<string, number> = {};

/** Routes whose path cannot be filled from the seeded things, and why that is safe. */
const NOT_WALKED: Record<string, string> = {};

async function seed(owner: string, name: string): Promise<Record<string, number>> {
  const { wf } = services;
  const ws = wf.createWorkspace(name, `${name} deals`, { owner });
  const book = (rent: number) => makeXlsx({ S: [[`${name} rent`, rent]] });
  const file = await wf.addFile(ws.id, `${name}.xlsx`, await book(1), owner);
  const draft = wf.startDraft(file.id, `${name} draft`, owner);
  const version = await wf.addDraftVersion(
    draft.id,
    await book(2),
    `${name} v`,
    owner,
    'upload',
    'x.xlsx',
  );
  const cr = await wf.openChangeRequest(draft.id, `${name} request`, `${name} why`, [], owner);
  const comment = await wf.addComment(cr.id, `${name} comment`, null, null, owner);
  const output = await wf.addKeyOutput(
    file.id,
    { label: `${name} output`, sheet: 'S', r: 1, c: 2 },
    owner,
  );
  const invitation = createInvitation(
    services.identity,
    owner,
    ws.id,
    { email: `${name.toLowerCase()}@example.com`, role: 'viewer' },
    'http://x',
  ).invitation;
  const webhook = services.db.webhooks.insert({
    workspaceId: ws.id,
    url: `https://${name.toLowerCase()}.example.com/hook`,
    description: `${name} hook`,
    events: '["file.created"]',
    active: true,
    secret: 'sealed',
    createdBy: owner,
  });
  // an answer kept for the owner's write, under a key only they used
  const now = Date.now();
  services.db.idempotency.begin(owner, `${owner}-kept-answer-key`, 'h', now, now + 3.6e6);
  services.db.idempotency.finish(
    {
      userId: owner,
      key: `${owner}-kept-answer-key`,
      hash: 'h',
      now,
      expiresAt: now + 3.6e6,
      workspaceId: ws.id,
    },
    200,
    JSON.stringify({ name: `${name} answer` }),
  );
  return {
    workspaces: ws.id,
    files: file.id,
    drafts: draft.id,
    'change-requests': cr.id,
    versions: version.id,
    main: wf.file(file.id).mainVersionId,
    comments: comment.id,
    'key-outputs': output.id,
    invitations: invitation.id,
    webhooks: webhook,
    'webhook-deliveries': services.db.deliveries.queue({ webhookId: webhook, event: 'ping' }),
  };
}

beforeAll(async () => {
  services = openTestServices();
  const hash = await services.identity.passwords.hash('a long password');
  for (const id of ['ana', 'bob'])
    services.db.users.insertAccount({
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
  // the other workspace first and last, so its rows sit on both sides of ours
  otherWorkspace = (await seed('bob', OTHER)).workspaces;
  Object.assign(ids, await seed('ana', 'Deals'));
  await seed('bob', `${OTHER}2`);
  server = await startTestServer(services);
  ana = new ApiClient(server);
  const signedIn = await ana.call('POST', '/auth/sign-in', {
    json: { email: 'ana@example.com', password: 'a long password' },
  });
  expect(signedIn.status).toBe(200);
}, PATIENT_TEST_MS);

afterAll(async () => {
  await server.close();
  await services.close();
}, PATIENT_TEST_MS);

/** The path with each parameter naming one of ana's things; null when one cannot be filled. */
function fill(path: string): string | null {
  const thing = /^\/([\w-]+)\//.exec(path)?.[1] ?? '';
  let unfilled = false;
  const filled = path.replace(/:(\w+)/g, (_, param: string) => {
    if (param === 'id' && ids[thing]) return String(ids[thing]);
    if (param === 'vid' || param === 'a') return String(ids.main);
    if (param === 'b') return String(ids.versions);
    if (param === 'userId') return 'ana';
    // someone else's key: the answer kept for it is theirs
    if (param === 'key') return 'bob-kept-answer-key';
    // the seeded request has no conflicts: the walk checks its refusal names nothing
    if (param === 'conflictId') return 'none';
    unfilled = true;
    return '';
  });
  return unfilled ? null : filled;
}

it('answers no GET with a row of a workspace the person is not in', async () => {
  const routes = apiRoutes({
    ...services,
    examplesDir: 'examples',
    maxUploadBytes: 1,
    version: '0',
  });
  const gets = routes.filter((r) => r.endpoint.method === 'GET');
  const unwalked: string[] = [];
  const leaks: string[] = [];
  let walked = 0;
  for (const { endpoint } of gets) {
    const key = `GET ${endpoint.path}`;
    const path = fill(endpoint.path);
    if (path === null) {
      if (!NOT_WALKED[key]) unwalked.push(key);
      continue;
    }
    const reply = await ana.call('GET', path);
    if (reply.json === undefined) continue;
    walked++;
    const text = JSON.stringify(reply.json);
    if (text.includes(OTHER)) leaks.push(`${key}: names ${OTHER}`);
    if (new RegExp(`"workspaceId":${otherWorkspace}\\b`).test(text))
      leaks.push(`${key}: has a row of workspace ${otherWorkspace}`);
  }
  expect(unwalked).toEqual([]);
  expect(leaks).toEqual([]);
  expect(walked).toBeGreaterThan(20);
});
