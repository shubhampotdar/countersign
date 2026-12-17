/**
 * Webhooks share the sender fairly and stop when told: people take turns, one
 * delivery in flight each, so one person's many slow webhooks hold up nobody
 * else; a webhook that timed out waits before its next try; a webhook turned
 * off sends nothing more; and events dropped for a full queue are counted on
 * the webhook and audited once.
 */
import net, { type AddressInfo } from 'node:net';
import { afterAll, beforeAll, describe, expect, it } from 'vitest';
import { seal } from '../../src/server/secret-box';
import { sendDue } from '../../src/server/webhooks/sender';
import { MAX_PENDING_DELIVERIES, type Webhook } from '../../src/shared/api/webhooks';
import { makeXlsx } from '../helpers';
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

let services: TestServices;
let server: TestServer;
let owner: ApiClient;
let workspaceId = 0;
let base = '';
/** requests that came in: when, and to which path */
const arrivals: Array<{ path: string; at: number }> = [];
const open = new Map<string, number>();
const most = new Map<string, number>();
const sockets = new Set<net.Socket>();
let listener: net.Server;

const TIMEOUT_MS = 300;
/** how long a /later receiver takes to answer: inside the time limit */
const LATER_MS = 150;

function person(id: string, hash: string | null): void {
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
}

/** A webhook made straight in the database by `createdBy`, to `path` on the receiver. */
function hook(createdBy: string, path: string): number {
  return services.db.webhooks.insert({
    workspaceId,
    url: `${base}${path}`,
    description: '',
    events: JSON.stringify(['file.created']),
    active: true,
    secret: seal('whsec_test', services.db.instanceKeys.get('secret-box')),
    createdBy,
  });
}

function pings(webhookId: number, count: number): number[] {
  return Array.from({ length: count }, () => {
    const id = services.db.deliveries.queue({ webhookId, event: 'ping' });
    services.db.deliveries.setPayload(id, '{}');
    return id;
  });
}

beforeAll(async () => {
  services = openTestServices();
  services.webhooks.allowPrivate = true;
  person('own', await services.identity.passwords.hash('a long password'));
  person('ann', null);
  person('bob', null);
  workspaceId = services.wf.createWorkspace('Hooks', '', {
    owner: 'own',
    members: { ann: 'owner', bob: 'owner' },
  }).id;
  server = await startTestServer(services);
  owner = new ApiClient(server);
  expect(
    (
      await owner.call('POST', '/auth/sign-in', {
        json: { email: 'own@example.com', password: 'a long password' },
      })
    ).status,
  ).toBe(200);
  // paths under /hang never answer, under /later answer a moment later; the rest answer at once
  listener = net.createServer((socket) => {
    sockets.add(socket);
    socket.on('close', () => sockets.delete(socket));
    socket.on('error', () => undefined);
    let head = '';
    socket.on('data', (chunk) => {
      if (head.includes('\r\n\r\n')) return;
      head += chunk.toString('latin1');
      if (!head.includes('\r\n\r\n')) return;
      const path = head.split(' ')[1];
      const who = path.split('/')[1];
      arrivals.push({ path, at: Date.now() });
      open.set(who, (open.get(who) ?? 0) + 1);
      most.set(who, Math.max(most.get(who) ?? 0, open.get(who) ?? 0));
      socket.on('close', () => open.set(who, (open.get(who) ?? 1) - 1));
      const answer = (): void => {
        socket.end('HTTP/1.1 204 No Content\r\nConnection: close\r\n\r\n');
      };
      if (path.includes('/later')) setTimeout(answer, LATER_MS);
      else if (!path.includes('/hang')) answer();
    });
  });
  await new Promise<void>((resolve) => listener.listen(0, '127.0.0.1', resolve));
  base = `http://127.0.0.1:${(listener.address() as AddressInfo).port}`;
}, PATIENT_TEST_MS);

afterAll(async () => {
  for (const socket of sockets) socket.destroy();
  await new Promise((resolve) => listener.close(resolve));
  await server.close();
  await services.close();
}, PATIENT_TEST_MS);

const settings = { allowPrivate: true, timeoutMs: TIMEOUT_MS };

describe('taking turns', () => {
  it('gives each person one delivery in flight, so many slow webhooks hold up nobody else', async () => {
    arrivals.length = 0;
    const slow = Array.from({ length: 6 }, (_, i) => hook('ann', `/ann/hang/${i}`));
    for (const id of slow) pings(id, 1);
    pings(hook('bob', '/bob/fast'), 1);
    await sendDue(services.db, settings, services.log);
    const bob = arrivals.findIndex((a) => a.path === '/bob/fast');
    expect(bob, 'bob was sent').toBeGreaterThanOrEqual(0);
    // alongside Ann's first: before her second, which starts only once her first has timed out
    const annsSecond = arrivals.filter((a) => a.path.startsWith('/ann/'))[1];
    expect(bob).toBeLessThan(arrivals.indexOf(annsSecond));
    expect(most.get('ann')).toBe(1);
    for (const id of slow) services.db.webhooks.delete(id);
  });

  it('holds back a webhook whose receiver did not answer before its next try', async () => {
    const id = hook('ann', '/ann/hang/held');
    const [first, second] = pings(id, 2);
    const now = Date.now();
    expect(await sendDue(services.db, settings, services.log, now)).toBe(1);
    expect(services.db.deliveries.get(first)).toMatchObject({ attempts: 1, status: 'pending' });
    expect(services.db.deliveries.get(second)).toMatchObject({ attempts: 0, status: 'pending' });
    const row = services.db.webhooks.get(id);
    expect(Date.parse(row?.heldUntil ?? '')).toBeGreaterThan(now);
    services.db.webhooks.delete(id);
  });
});

describe('a webhook turned off', () => {
  it('sends nothing: waiting deliveries are closed with the reason, and a ping is refused', async () => {
    const made = await owner.call('POST', `/workspaces/${workspaceId}/webhooks`, {
      json: { url: `${base}/own/fast`, events: ['file.created'] },
    });
    expect(made.status, JSON.stringify(made.json)).toBe(200);
    const id = (made.json as { webhook: Webhook }).webhook.id;
    const waiting = pings(id, 3);
    const off = await owner.call('PATCH', `/webhooks/${id}`, {
      json: { ...shown.webhook(services, id), active: false },
    });
    expect(off.status).toBe(200);
    for (const delivery of waiting)
      expect(services.db.deliveries.get(delivery)).toMatchObject({
        status: 'failed',
        error: 'Not sent: the webhook was turned off.',
      });
    const ping = await owner.call('POST', `/webhooks/${id}/ping`);
    expect(ping.status).toBe(409);
    expect(ping.json).toMatchObject({ reason: 'webhook_inactive' });
    const again = await owner.call('POST', `/webhook-deliveries/${waiting[0]}/redeliver`);
    expect(again.status).toBe(409);
    // whatever still finds its way into the queue is not sent
    pings(id, 1);
    expect(await sendDue(services.db, settings, services.log)).toBe(0);
    await owner.call('DELETE', `/webhooks/${id}`);
  });
});

describe('a webhook turned off while a delivery is in flight', () => {
  it('records the try that was cut off as tried once, not retried, and does not reopen it', async () => {
    const id = hook('own', '/own/hang/off');
    const [delivery] = pings(id, 1);
    const sending = sendDue(services.db, settings, services.log);
    await expect.poll(() => arrivals.some((a) => a.path === '/own/hang/off'), PATIENT).toBe(true);
    expect(
      (
        await owner.call('PATCH', `/webhooks/${id}`, {
          json: { ...shown.webhook(services, id), active: false },
        })
      ).status,
    ).toBe(200);
    await sending;
    // it was sent: the log says so, and that it is not tried again
    expect(services.db.deliveries.get(delivery)).toMatchObject({
      status: 'failed',
      attempts: 1,
      error: expect.stringMatching(
        /^.+\. The webhook was turned off while this was being sent, so it is not tried again\.$/,
      ),
    });
    // on again: nothing waits, so nothing is sent
    await owner.call('PATCH', `/webhooks/${id}`, {
      json: { ...shown.webhook(services, id), active: true },
    });
    expect(await sendDue(services.db, settings, services.log)).toBe(0);
    services.db.webhooks.delete(id);
  });

  it('records a delivery the receiver took while it was being turned off as delivered', async () => {
    const id = hook('own', '/own/later/off');
    const [delivery] = pings(id, 1);
    const sending = sendDue(services.db, settings, services.log);
    await expect.poll(() => arrivals.some((a) => a.path === '/own/later/off'), PATIENT).toBe(true);
    await owner.call('PATCH', `/webhooks/${id}`, {
      json: { ...shown.webhook(services, id), active: false },
    });
    await sending;
    expect(services.db.deliveries.get(delivery)).toMatchObject({
      status: 'delivered',
      attempts: 1,
      responseStatus: 204,
      error: null,
    });
    services.db.webhooks.delete(id);
  });
});

describe('a PATCH to a webhook', () => {
  it('changes nothing when it changes nothing; turning it on again restarts the count, not a hold-back', async () => {
    const id = hook('own', '/own/hang/patch');
    pings(id, 1);
    await sendDue(services.db, settings, services.log);
    const held = services.db.webhooks.get(id);
    expect(held?.consecutiveFailures).toBe(1);
    expect(Date.parse(held?.heldUntil ?? '')).toBeGreaterThan(Date.now());
    // already on: nothing changes
    await owner.call('PATCH', `/webhooks/${id}`, {
      json: { ...shown.webhook(services, id), active: true },
    });
    expect(services.db.webhooks.get(id)).toMatchObject({
      consecutiveFailures: 1,
      heldUntil: held?.heldUntil,
    });
    // off, then on: the failures start again, the hold-back runs out when it would have
    await owner.call('PATCH', `/webhooks/${id}`, {
      json: { ...shown.webhook(services, id), active: false },
    });
    await owner.call('PATCH', `/webhooks/${id}`, {
      json: { ...shown.webhook(services, id), active: true },
    });
    expect(services.db.webhooks.get(id)).toMatchObject({
      consecutiveFailures: 0,
      heldUntil: held?.heldUntil,
    });
    services.db.webhooks.delete(id);
  });
});

describe('events dropped for a full queue', () => {
  it('are counted on the webhook, with when the first was, and audited once per run', async () => {
    const made = await owner.call('POST', `/workspaces/${workspaceId}/webhooks`, {
      json: { url: `${base}/own/fast`, events: ['file.created'] },
    });
    const id = (made.json as { webhook: Webhook }).webhook.id;
    pings(id, MAX_PENDING_DELIVERIES);
    for (const name of ['One.xlsx', 'Two.xlsx'])
      await services.wf.addFile(workspaceId, name, await makeXlsx({ S: [[name]] }), 'own');
    const list = await owner.call('GET', `/workspaces/${workspaceId}/webhooks`);
    const view = (list.json as { items: Webhook[] }).items.find((w) => w.id === id);
    expect(view).toMatchObject({ droppedCount: 2, droppedSince: expect.any(String) });
    const entries = services.db.audit
      .newest({}, 50)
      .filter((e) => e.action === 'webhook-deliveries-dropped' && e.targetId === String(id));
    expect(entries).toHaveLength(1);
    await owner.call('DELETE', `/webhooks/${id}`);
  });
});
