/**
 * Demo mode (D9): a visitor is the first sample person without doing
 * anything, becomes another from the menu, and finds accounts, passwords,
 * invitations, API tokens and session lists turned off.
 */
import { afterAll, beforeAll, describe, expect, it } from 'vitest';
import type { Me } from '../../src/shared/api/identity';
import { allEndpoints } from './schema-walk';
import {
  addPeople,
  ApiClient,
  openTestServices,
  startTestServer,
  type TestServer,
  type TestServices,
  shown,
  PATIENT_TEST_MS,
} from './harness';

let services: TestServices;
let server: TestServer;
let workspaceId = 0;

beforeAll(async () => {
  services = openTestServices({ demo: true });
  addPeople(services, [
    ['priya', 'Priya', 'Analyst'],
    ['marcus', 'Marcus', 'Associate'],
  ]);
  workspaceId = services.wf.createWorkspace('Deals', '', {
    members: { priya: 'owner', marcus: 'owner' },
  }).id;
  server = await startTestServer(services);
}, PATIENT_TEST_MS);

afterAll(async () => {
  await server.close();
  services.close();
}, PATIENT_TEST_MS);

async function me(client: ApiClient): Promise<Me> {
  const reply = await client.call('GET', '/me');
  expect(reply.status).toBe(200);
  return reply.json as Me;
}

describe('demo mode', () => {
  it('says so, and needs no setup', async () => {
    const reply = await new ApiClient(server).call('GET', '/instance');
    expect(reply.json).toMatchObject({ demo: true, setupRequired: false, emailEnabled: false });
  });

  it('makes a visitor the first sample person, with no session', async () => {
    const visitor = new ApiClient(server);
    expect((await me(visitor)).id).toBe('priya');
    expect(visitor.cookie).toBeUndefined();
    expect(services.db.sessions.ofUser('priya')).toHaveLength(0);
  });

  it('lets a visitor become another sample person, and go back by signing out', async () => {
    const visitor = new ApiClient(server);
    const signedIn = await visitor.call('POST', '/demo/sign-in', { json: { userId: 'marcus' } });
    expect(signedIn.status).toBe(200);
    expect(signedIn.json).toMatchObject({ id: 'marcus', email: null, role: 'member' });
    expect(visitor.cookie).toMatch(/^countersign_session=/);
    expect((await me(visitor)).id).toBe('marcus');
    // what they do is done as that person
    await visitor.call('PATCH', `/workspaces/${workspaceId}/settings`, {
      json: { ...shown.settings(services, workspaceId), requireChecks: true },
    });
    const line = services.lines.filter((l) => l.message === 'Request').at(-1);
    expect(line).toMatchObject({ userId: 'marcus', status: 200 });
    // changing person again replaces the session rather than adding one
    await visitor.demoSignIn('priya');
    expect(services.db.sessions.ofUser('marcus')).toHaveLength(0);
    await visitor.call('POST', '/auth/sign-out');
    expect(visitor.cookie).toBeUndefined();
    expect((await me(visitor)).id).toBe('priya');
  });

  it('never becomes a person with a password, or one who does not exist', async () => {
    services.db.users.insertAccount({
      id: 'real',
      name: 'Real Account',
      title: '',
      team: '',
      initials: 'RA',
      color: '#000',
      email: 'real@example.com',
      role: 'admin',
      passwordHash: await services.identity.passwords.hash('a real password'),
    });
    const visitor = new ApiClient(server);
    for (const userId of ['real', 'nobody'])
      expect(
        (await visitor.call('POST', '/demo/sign-in', { json: { userId } })).status,
        userId,
      ).toBe(404);
  });

  it('never becomes someone the seed did not make, even without a password', async () => {
    // an administrator made by `countersign user create --admin`, whose link is unused
    services.db.users.insertAccount({
      id: 'pending',
      name: 'Pending Admin',
      title: '',
      team: '',
      initials: 'PA',
      color: '#000',
      email: 'pending@example.com',
      role: 'admin',
      passwordHash: null,
    });
    services.db.users.insert({
      id: 'plain',
      name: 'Plain',
      title: '',
      team: '',
      initials: 'P',
      color: '#000',
    });
    const visitor = new ApiClient(server);
    for (const userId of ['pending', 'plain'])
      expect(
        (await visitor.call('POST', '/demo/sign-in', { json: { userId } })).status,
        userId,
      ).toBe(404);
    expect(services.db.users.firstSample()?.id).toBe('priya');
  });

  it('mounts no administration route at all: they answer as routes that do not exist', async () => {
    const visitor = new ApiClient(server);
    const admin = allEndpoints().filter((e) => e.group === 'admin');
    expect(admin.length).toBeGreaterThan(0);
    for (const e of admin) {
      const url = e.path.replace(/:\w+/g, '1');
      const reply = await visitor.call(e.method, url, e.method === 'GET' ? {} : { json: {} });
      expect(reply.status, `${e.method} ${url}`).toBe(404);
      expect((reply.json as { error: string }).error).toBe(`No API route for ${e.method} ${url}`);
    }
  });

  it('turns off accounts, passwords, invitations, tokens and session lists', async () => {
    const visitor = await new ApiClient(server).demoSignIn('marcus');
    const refused: Array<[string, string, unknown?]> = [
      [
        'POST',
        '/auth/setup',
        { name: 'Eve', email: 'eve@example.com', password: 'a long password' },
      ],
      ['POST', '/auth/sign-in', { email: 'real@example.com', password: 'a real password' }],
      ['POST', '/auth/password-reset', { email: 'real@example.com' }],
      ['POST', '/auth/password-reset/complete', { token: 'x', password: 'a long password' }],
      ['PATCH', '/me', { title: 'Boss' }],
      ['POST', '/me/password', { currentPassword: 'x', newPassword: 'a long password' }],
      ['GET', '/me/sessions'],
      ['POST', '/me/sessions/end-others'],
      ['POST', '/me/tokens', { name: 'Script', scope: 'write', expiresAt: null }],
      [
        'POST',
        `/workspaces/${workspaceId}/invitations`,
        { email: 'x@example.com', role: 'editor' },
      ],
      ['POST', '/invitations/lookup', { token: 'x' }],
      ['POST', '/invitations/accept', { token: 'x' }],
    ];
    for (const [method, url, json] of refused) {
      const reply = await visitor.call(method, url, json === undefined ? {} : { json });
      expect(reply.status, `${method} ${url}`).toBe(403);
      expect((reply.json as { error: string }).error, `${method} ${url}`).toMatch(
        /turned off in the demo|demo has no passwords/,
      );
    }
  });
});
