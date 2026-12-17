/**
 * Webhooks and the name lookup (D19): the connection goes to the address that
 * was checked, and a person who loses the right to manage webhooks while the
 * name is looked up cannot write. The lookup is replaced here, so a name can
 * resolve differently each time and be held while the test acts.
 */
import type * as dnsPromises from 'node:dns/promises';
import http from 'node:http';
import type { AddressInfo } from 'node:net';
import { afterAll, beforeAll, describe, expect, it, vi } from 'vitest';
import { post } from '../../src/server/webhooks/sender';
import {
  ApiClient,
  openTestServices,
  startTestServer,
  type TestServer,
  type TestServices,
  shown,
  PATIENT,
  PATIENT_TEST_MS,
} from './harness';

type Found = Array<{ address: string; family: number }>;

const dns = vi.hoisted(() => ({
  /** the answers to give, in turn; the last is given again once the rest are used */
  answers: [] as Array<Array<{ address: string; family: number }>>,
  calls: 0,
  /** while set, a lookup waits for it */
  held: null as Promise<void> | null,
}));

vi.mock('node:dns/promises', async (original) => ({
  ...(await original<typeof dnsPromises>()),
  lookup: async (): Promise<Found> => {
    dns.calls++;
    if (dns.held) await dns.held;
    return dns.answers.length > 1 ? (dns.answers.shift() ?? []) : (dns.answers[0] ?? []);
  },
}));

/** Hold the next lookups until the returned function is called. */
function holdLookups(): () => void {
  const release: Array<() => void> = [];
  dns.held = new Promise<void>((resolve) => release.push(resolve));
  return () => {
    dns.held = null;
    for (const resolve of release) resolve();
  };
}

/** Wait until a lookup after the first `calls` has started. */
async function lookupStarted(calls: number): Promise<void> {
  await vi.waitFor(() => expect(dns.calls).toBeGreaterThan(calls), PATIENT);
}

describe('the address a delivery is sent to', () => {
  let receiver: http.Server;
  let port = 0;
  const hosts: string[] = [];

  beforeAll(async () => {
    receiver = http.createServer((req, res) => {
      hosts.push(req.headers.host ?? '');
      req.resume();
      req.on('end', () => res.writeHead(204).end());
    });
    await new Promise<void>((resolve) => receiver.listen(0, '127.0.0.1', resolve));
    port = (receiver.address() as AddressInfo).port;
  }, PATIENT_TEST_MS);

  afterAll(() => new Promise((resolve) => receiver.close(resolve)));

  it('is the one that was checked, however the name resolves the next time', async () => {
    // the first lookup finds this machine; any later one would find another address, and
    // the name itself does not resolve outside this test, so only the checked address works
    dns.answers = [[{ address: '127.0.0.1', family: 4 }], [{ address: '192.0.2.1', family: 4 }]];
    dns.calls = 0;
    const result = await post(`http://hook.rebind.test:${port}/`, '{}', {}, { allowPrivate: true });
    expect(result).toMatchObject({ ok: true, responseStatus: 204 });
    expect(dns.calls).toBe(1);
    expect(hosts).toEqual([`hook.rebind.test:${port}`]);
  });

  it('is refused when any address the name has is private', async () => {
    dns.answers = [
      [
        { address: '93.184.215.14', family: 4 },
        { address: '::ffff:0:127.0.0.1', family: 6 },
      ],
    ];
    const result = await post('http://hook.rebind.test/', '{}', {}, { allowPrivate: false });
    expect(result).toMatchObject({
      ok: false,
      final: true,
      error: expect.stringMatching(/private/),
    });
  });
});

describe('a webhook written after the name lookup', () => {
  let services: TestServices;
  let server: TestServer;
  let owner: ApiClient;
  let workspaceId = 0;

  beforeAll(async () => {
    services = openTestServices();
    services.webhooks.allowPrivate = false;
    const hash = await services.identity.passwords.hash('a long password');
    services.db.users.insertAccount({
      id: 'own',
      name: 'Olu Owner',
      title: '',
      team: '',
      initials: 'OO',
      color: '#000',
      email: 'own@example.com',
      role: 'member',
      passwordHash: hash,
    });
    workspaceId = services.wf.createWorkspace('Deals', '', { owner: 'own' }).id;
    server = await startTestServer(services);
    owner = new ApiClient(server);
    const signedIn = await owner.call('POST', '/auth/sign-in', {
      json: { email: 'own@example.com', password: 'a long password' },
    });
    expect(signedIn.status).toBe(200);
    dns.answers = [[{ address: '93.184.215.14', family: 4 }]];
  }, PATIENT_TEST_MS);

  afterAll(async () => {
    await server.close();
    services.close();
  }, PATIENT_TEST_MS);

  it('is not changed by an owner made an editor while the name was looked up', async () => {
    const made = await owner.call('POST', `/workspaces/${workspaceId}/webhooks`, {
      json: { url: 'https://hooks.example.test/a', events: ['file.created'] },
    });
    expect(made.status).toBe(200);
    const { id } = (made.json as { webhook: { id: number } }).webhook;

    const release = holdLookups();
    const calls = dns.calls;
    const pending = owner.call('PATCH', `/webhooks/${id}`, {
      json: { ...shown.webhook(services, id), url: 'https://hooks.example.test/b' },
    });
    await lookupStarted(calls);
    services.db.members.put(workspaceId, 'own', 'editor');
    release();
    const changed = await pending;
    services.db.members.put(workspaceId, 'own', 'owner');
    expect(changed.status).toBe(403);
    expect(services.db.webhooks.get(id)?.url).toBe('https://hooks.example.test/a');
  });

  it('is not made by an owner removed while the name was looked up', async () => {
    const before = services.db.webhooks.count(workspaceId);
    const release = holdLookups();
    const calls = dns.calls;
    const pending = owner.call('POST', `/workspaces/${workspaceId}/webhooks`, {
      json: { url: 'https://hooks.example.test/c', events: ['file.created'] },
    });
    await lookupStarted(calls);
    services.db.members.remove(workspaceId, 'own');
    release();
    const made = await pending;
    expect(made.status).toBe(404);
    expect(services.db.webhooks.count(workspaceId)).toBe(before);
  });
});
