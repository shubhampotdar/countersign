/**
 * Creating a workspace: anyone signed in can, with a session and not a token,
 * and becomes its owner.
 */
import { afterAll, beforeAll, describe, expect, it } from 'vitest';
import { ErrorBody } from '../../src/shared/api/common';
import type { TokenCreated } from '../../src/shared/api/tokens';
import type { WorkspaceRecord } from '../../src/shared/api/records';
import {
  ApiClient,
  openTestServices,
  type Reply,
  startTestServer,
  type TestServer,
  type TestServices,
  PATIENT_TEST_MS,
} from './harness';

let services: TestServices;
let server: TestServer;
let admin: ApiClient;

beforeAll(async () => {
  services = openTestServices();
  server = await startTestServer(services);
  admin = new ApiClient(server);
  const setup = await admin.call('POST', '/auth/setup', {
    json: { name: 'Ada Admin', email: 'ada@example.com', password: 'correct horse battery' },
  });
  expect(setup.status).toBe(200);
}, PATIENT_TEST_MS);

afterAll(async () => {
  await server.close();
  services.close();
}, PATIENT_TEST_MS);

const create = (client: ApiClient, json: unknown): Promise<Reply> =>
  client.call('POST', '/workspaces', { json });

describe('creating a workspace', () => {
  it('makes the person creating it its owner, with the default rules', async () => {
    const reply = await create(admin, { name: '  Harbor Way  ', description: 'Acquisition' });
    expect(reply.status, JSON.stringify(reply.json)).toBe(200);
    const workspace = reply.json as WorkspaceRecord;
    expect(workspace).toMatchObject({
      name: 'Harbor Way',
      description: 'Acquisition',
      requiredApprovals: 1,
      requireChecks: true,
      dismissStaleApprovals: true,
    });
    const me = services.db.users.byEmail('ada@example.com');
    expect(services.db.members.get(workspace.id, me?.id ?? '')?.role).toBe('owner');
  });

  it('needs a name, says so in words, and leaves out the description when not given', async () => {
    const blank = await create(admin, { name: '   ' });
    expect(blank.status).toBe(400);
    expect(ErrorBody.parse(blank.json).fields).toEqual([
      { path: 'name', message: 'must not be empty' },
    ]);
    const long = await create(admin, { name: 'x'.repeat(81) });
    expect(ErrorBody.parse(long.json).fields).toEqual([
      { path: 'name', message: 'must be at most 80 characters' },
    ]);
    const bare = await create(admin, { name: 'Fund II' });
    expect((bare.json as WorkspaceRecord).description).toBe('');
  });

  it('needs a session: an API token cannot, nor can nobody', async () => {
    const token = await admin.call('POST', '/me/tokens', {
      json: { name: 'Script', scope: 'write', expiresAt: null },
    });
    const { secret } = token.json as TokenCreated;
    const script = new ApiClient(server, { authorization: `Bearer ${secret}` });
    expect((await create(script, { name: 'By a script' })).status).toBe(403);
    expect((await create(new ApiClient(server), { name: 'By nobody' })).status).toBe(401);
    expect(services.db.workspaces.all().map((w) => w.name)).not.toContain('By a script');
  });

  it('is limited per person, since each one writes a workspace and an audit row', async () => {
    const before = services.db.workspaces.all().length;
    let refused: Reply | undefined;
    for (let i = 0; i < 30 && !refused; i++) {
      const reply = await create(admin, { name: `Workspace ${i}` });
      if (reply.status !== 200) refused = reply;
    }
    expect(refused?.status).toBe(429);
    expect(refused?.headers.get('retry-after')).toBeTruthy();
    // twenty an hour, whatever the earlier tests made
    expect(services.db.workspaces.all().length - before).toBeLessThanOrEqual(20);
  });
});
