/**
 * The webhook sender under load (D19): a slow receiver holds up nobody else,
 * one webhook's backlog does not starve another's, a receiver's answer is not
 * read past a few bytes, the queue and the log stay bounded, and a webhook
 * that fails for long is turned off.
 */
import http from 'node:http';
import net, { type AddressInfo } from 'node:net';
import { afterAll, afterEach, beforeAll, describe, expect, it, vi } from 'vitest';
import { seal } from '../../src/server/secret-box';
import { CONCURRENCY, post, sendDue, startSender } from '../../src/server/webhooks/sender';
import {
  DISABLE_AFTER_FAILURES,
  KEEP_DELIVERIES,
  MAX_PENDING_DELIVERIES,
  SENDS_PER_PERSON,
} from '../../src/shared/api/webhooks';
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

const HOUR_MS = 60 * 60_000;

/** A webhook made straight in the database, to `url`, for `events`. */
function makeWebhook(
  services: TestServices,
  workspaceId: number,
  url: string,
  events = ['file.created'],
  createdBy = 'own',
): number {
  return services.db.webhooks.insert({
    workspaceId,
    url,
    description: '',
    events: JSON.stringify(events),
    active: true,
    secret: seal('whsec_test', services.db.instanceKeys.get('secret-box')),
    createdBy,
  });
}

/** Queue `count` pings to a webhook. */
function queuePings(services: TestServices, webhookId: number, count: number): number[] {
  const ids: number[] = [];
  for (let i = 0; i < count; i++) {
    const id = services.db.deliveries.queue({ webhookId, event: 'ping' });
    services.db.deliveries.setPayload(id, '{}');
    ids.push(id);
  }
  return ids;
}

function addOwner(services: TestServices, hash: string, id = 'own'): void {
  services.db.users.insertAccount({
    id,
    name: `Owner ${id}`,
    title: '',
    team: '',
    initials: 'OO',
    color: '#000',
    email: `${id}@example.com`,
    role: 'member',
    passwordHash: hash,
  });
}

describe('sending', () => {
  let services: TestServices;
  const servers: net.Server[] = [];
  const sockets = new Set<net.Socket>();

  beforeAll(async () => {
    services = openTestServices();
    const hash = await services.identity.passwords.hash('a long password');
    // people take turns, one delivery in flight each: these make webhooks of their own
    for (const id of ['own', 'b', 'c', 'd', 'e', 'f']) addOwner(services, hash, id);
  }, PATIENT_TEST_MS);

  afterEach(() => {
    for (const socket of sockets) socket.destroy();
    sockets.clear();
  });

  afterAll(async () => {
    for (const server of servers) await new Promise((resolve) => server.close(resolve));
    await services.close();
  }, PATIENT_TEST_MS);

  /** A raw receiver on an ephemeral port; `onRequest` gets the socket once the request is in. */
  async function receiver(onRequest: (socket: net.Socket, path: string) => void): Promise<string> {
    const server = net.createServer((socket) => {
      sockets.add(socket);
      socket.on('close', () => sockets.delete(socket));
      socket.on('error', () => undefined);
      let head = '';
      socket.on('data', (chunk) => {
        if (head.includes('\r\n\r\n')) return;
        head += chunk.toString('latin1');
        if (head.includes('\r\n\r\n')) onRequest(socket, head.split(' ')[1]);
      });
    });
    servers.push(server);
    await new Promise<void>((resolve) => server.listen(0, '127.0.0.1', resolve));
    return `http://127.0.0.1:${(server.address() as AddressInfo).port}`;
  }

  it('does not let a slow receiver hold up another person’s webhook, and gives each try one deadline', async () => {
    const workspace = (name: string) => services.wf.createWorkspace(name, '', { owner: 'own' }).id;
    let slowClosed = false;
    const slowUrl = await receiver((socket) => {
      // a header byte every 300 ms: never idle long, never done
      const head = `HTTP/1.1 200 OK\r\nX-Pad: ${'a'.repeat(1000)}`;
      let i = 0;
      const timer = setInterval(() => socket.write(head[i++ % head.length]), 300);
      socket.on('close', () => {
        clearInterval(timer);
        slowClosed = true;
      });
    });
    const healthyUrl = await receiver((socket) =>
      socket.end('HTTP/1.1 204 No Content\r\nConnection: close\r\n\r\n'),
    );
    const slow = makeWebhook(services, workspace('Slow'), `${slowUrl}/slow`);
    const healthy = makeWebhook(
      services,
      workspace('Healthy'),
      `${healthyUrl}/healthy`,
      ['file.created'],
      'b',
    );
    const [slowDelivery] = queuePings(services, slow, 1);
    const [healthyDelivery] = queuePings(services, healthy, 1);

    const started = Date.now();
    const sender = startSender(services.db, { allowPrivate: true, timeoutMs: 2_000 }, services.log);
    try {
      sender.wake();
      await vi.waitFor(
        () => expect(services.db.deliveries.get(healthyDelivery)?.status).toBe('delivered'),
        PATIENT,
      );
      // not held behind the slow one: that one is still on its first try
      expect(services.db.deliveries.get(slowDelivery)?.attempts).toBe(0);
      // the slow one is cut off at its deadline, however steadily it trickles
      await vi.waitFor(
        () =>
          expect(services.db.deliveries.get(slowDelivery)).toMatchObject({
            attempts: 1,
            status: 'pending',
            error: 'No answer within 2 seconds.',
          }),
        PATIENT,
      );
      // cut off at all, though it never stops trickling: no deadline that each byte restarts
      expect(Date.now() - started).toBeLessThan(PATIENT.timeout);
      await vi.waitFor(() => expect(slowClosed).toBe(true), PATIENT);
    } finally {
      sender.stop();
    }
  });

  it('sends several at once, one per person, taking people in turn', async () => {
    const workspaceId = services.wf.createWorkspace('Many', '', { owner: 'own' }).id;
    const order: string[] = [];
    const open = new Map<string, number>();
    let most = 0;
    const mostPerWebhook = new Map<string, number>();
    const url = await receiver((socket, path) => {
      order.push(path);
      open.set(path, (open.get(path) ?? 0) + 1);
      mostPerWebhook.set(path, Math.max(mostPerWebhook.get(path) ?? 0, open.get(path) ?? 0));
      most = Math.max(
        most,
        [...open.values()].reduce((a, b) => a + b, 0),
      );
      setTimeout(() => {
        open.set(path, (open.get(path) ?? 1) - 1);
        socket.end('HTTP/1.1 204 No Content\r\nConnection: close\r\n\r\n');
      }, 30);
    });
    // the first webhook has a backlog of 30; five others one delivery each, queued after it
    const busy = makeWebhook(services, workspaceId, `${url}/busy`);
    queuePings(services, busy, 30);
    const others = ['b', 'c', 'd', 'e', 'f'].map((name) =>
      makeWebhook(services, workspaceId, `${url}/${name}`, ['file.created'], name),
    );
    for (const id of others) queuePings(services, id, 1);

    expect(await sendDue(services.db, { allowPrivate: true }, services.log)).toBe(35);
    expect(order).toHaveLength(35);
    expect(Math.max(...mostPerWebhook.values())).toBe(1);
    expect(most).toBe(CONCURRENCY);
    // every other webhook is served before the backlog's third delivery
    const thirdOfBacklog = order.flatMap((path, i) => (path === '/busy' ? [i] : []))[2];
    for (const name of ['/b', '/c', '/d', '/e', '/f'])
      expect(order.indexOf(name), name).toBeLessThan(thirdOfBacklog);
  });

  it('reads no more than a few bytes of an answer, then closes the connection', async () => {
    let closed = false;
    let written = 0;
    const url = await receiver((socket) => {
      socket.write('HTTP/1.1 200 OK\r\nTransfer-Encoding: chunked\r\n\r\n');
      const timer = setInterval(() => {
        const chunk = 'x'.repeat(16 * 1024);
        written += chunk.length;
        socket.write(`${chunk.length.toString(16)}\r\n${chunk}\r\n`);
      }, 20);
      socket.on('close', () => {
        clearInterval(timer);
        closed = true;
      });
    });
    const result = await post(`${url}/endless`, '{}', {}, { allowPrivate: true });
    expect(result).toMatchObject({ ok: true, responseStatus: 200 });
    await vi.waitFor(() => expect(closed).toBe(true), PATIENT);
    expect(written).toBeLessThan(256 * 1024);
  });

  it('keeps the log of each webhook to so many deliveries, and so many days', () => {
    const workspaceId = services.wf.createWorkspace('Log', '', { owner: 'own' }).id;
    const id = makeWebhook(services, workspaceId, 'http://127.0.0.1:9/log');
    const other = makeWebhook(services, workspaceId, 'http://127.0.0.1:9/other');
    const delivered = (ids: number[]) => {
      for (const d of ids)
        services.db.deliveries.attempted(d, {
          status: 'delivered',
          responseStatus: 204,
          error: null,
          durationMs: 1,
          next: null,
        });
    };
    delivered(queuePings(services, id, KEEP_DELIVERIES + 10));
    delivered(queuePings(services, other, 5));
    const waiting = queuePings(services, id, 3);
    const count = (webhookId: number) =>
      services.db.deliveries.page(webhookId, Number.MAX_SAFE_INTEGER, 10 * KEEP_DELIVERIES).length;
    const now = Date.now();
    services.db.deliveries.prune(new Date(now - 30 * 24 * HOUR_MS).toISOString(), KEEP_DELIVERIES);
    expect(count(id)).toBe(KEEP_DELIVERIES);
    expect(count(other)).toBe(5);
    // what waits to be sent is kept, however old
    for (const d of waiting) expect(services.db.deliveries.get(d)?.status).toBe('pending');
    services.db.deliveries.prune(new Date(now + HOUR_MS).toISOString(), KEEP_DELIVERIES);
    expect(count(id)).toBe(3);
    expect(count(other)).toBe(0);
  });
});

describe('limits on a webhook', () => {
  let services: TestServices;
  let server: TestServer;
  let owner: ApiClient;
  let workspaceId = 0;
  let receiver: http.Server;
  let receiverUrl = '';
  let answer = 500;

  beforeAll(async () => {
    services = openTestServices();
    services.webhooks.allowPrivate = true;
    addOwner(services, await services.identity.passwords.hash('a long password'));
    workspaceId = services.wf.createWorkspace('Deals', '', { owner: 'own' }).id;
    server = await startTestServer(services);
    owner = new ApiClient(server);
    const signedIn = await owner.call('POST', '/auth/sign-in', {
      json: { email: 'own@example.com', password: 'a long password' },
    });
    expect(signedIn.status).toBe(200);
    receiver = http.createServer((req, res) => {
      req.resume();
      req.on('end', () => res.writeHead(answer).end());
    });
    await new Promise<void>((resolve) => receiver.listen(0, '127.0.0.1', resolve));
    receiverUrl = `http://127.0.0.1:${(receiver.address() as AddressInfo).port}/hook`;
  }, PATIENT_TEST_MS);

  afterAll(async () => {
    await new Promise((resolve) => receiver.close(resolve));
    await server.close();
    await services.close();
  }, PATIENT_TEST_MS);

  const create = async (url = receiverUrl): Promise<number> => {
    const reply = await owner.call('POST', `/workspaces/${workspaceId}/webhooks`, {
      json: { url, events: ['file.created'] },
    });
    expect(reply.status).toBe(200);
    return (reply.json as { webhook: { id: number } }).webhook.id;
  };

  it('lets so many deliveries wait, refusing a ping beyond that and dropping the oldest for an event', async () => {
    const id = await create();
    const queued = queuePings(services, id, MAX_PENDING_DELIVERIES);
    const ping = await owner.call('POST', `/webhooks/${id}/ping`);
    expect(ping.status).toBe(429);
    expect(ping.json).toMatchObject({ code: 'rate_limited' });
    const redeliver = await owner.call('POST', `/webhook-deliveries/${queued[5]}/redeliver`);
    expect(redeliver.status).toBe(429);

    // an event is never refused: the oldest waiting delivery makes way for it
    await services.wf.addFile(workspaceId, 'Model.xlsx', await makeXlsx({ S: [['a', 1]] }), 'own');
    const pending = services.db.deliveries
      .page(id, Number.MAX_SAFE_INTEGER, 1000)
      .filter((d) => d.status === 'pending');
    expect(pending).toHaveLength(MAX_PENDING_DELIVERIES);
    expect(pending[0].event).toBe('file.created');
    expect(services.db.deliveries.get(queued[0])).toMatchObject({
      status: 'failed',
      error: expect.stringMatching(/waiting/),
    });
    await owner.call('DELETE', `/webhooks/${id}`);
  });

  it('turns a webhook off after a long run of failures, and on again when its owner says', async () => {
    const id = await create();
    answer = 500;
    const settings = { allowPrivate: true };
    const now = Date.now();
    // many failures at once, as in a short outage, are not enough
    queuePings(services, id, DISABLE_AFTER_FAILURES + 5);
    await sendDue(services.db, settings, services.log, now);
    expect(services.db.webhooks.get(id)?.active).toBe(true);
    // still failing more than a day later: turned off
    await sendDue(services.db, settings, services.log, now + 25 * HOUR_MS);
    const listed = await owner.call('GET', `/workspaces/${workspaceId}/webhooks`);
    const [hook] = (listed.json as { items: Array<Record<string, unknown>> }).items.filter(
      (w) => w.id === id,
    );
    expect(hook).toMatchObject({
      active: false,
      disabledAt: expect.any(String),
      disabledReason: expect.stringMatching(/failed/),
    });
    const audit = services.db.audit.newest({}, 50);
    expect(audit.find((e) => e.action === 'webhook-disabled')).toMatchObject({
      actorId: null,
      targetType: 'webhook',
      targetId: String(id),
      workspaceId,
    });
    // what was waiting is not sent to a webhook turned off
    expect(
      services.db.deliveries
        .page(id, Number.MAX_SAFE_INTEGER, 1000)
        .filter((d) => d.status === 'pending'),
    ).toEqual([]);

    const on = await owner.call('PATCH', `/webhooks/${id}`, {
      json: { ...shown.webhook(services, id), active: true },
    });
    expect(on.status).toBe(200);
    expect(on.json).toMatchObject({ active: true, disabledAt: null, disabledReason: null });
    // its count starts again: one more failure does not turn it off
    answer = 500;
    queuePings(services, id, 1);
    await sendDue(services.db, settings, services.log, now + 26 * HOUR_MS);
    expect(services.db.webhooks.get(id)?.active).toBe(true);
    await owner.call('DELETE', `/webhooks/${id}`);
  });

  it('limits how many test deliveries and redeliveries a person asks for', async () => {
    const id = await create();
    // another owner, who has sent nothing yet
    addOwner(services, await services.identity.passwords.hash('a long password'), 'own2');
    services.db.members.put(workspaceId, 'own2', 'owner');
    const second = new ApiClient(server);
    const signedIn = await second.call('POST', '/auth/sign-in', {
      json: { email: 'own2@example.com', password: 'a long password' },
    });
    expect(signedIn.status).toBe(200);
    let last = 0;
    for (let i = 0; i < SENDS_PER_PERSON.max; i++) {
      const ping = await second.call('POST', `/webhooks/${id}/ping`);
      expect(ping.status, `ping ${i + 1}`).toBe(200);
      last = (ping.json as { id: number }).id;
    }
    const over = await second.call('POST', `/webhooks/${id}/ping`);
    expect(over.status).toBe(429);
    expect(over.json).toMatchObject({
      code: 'rate_limited',
      error: expect.stringMatching(/Too many/),
    });
    expect(over.headers.get('retry-after')).toMatch(/^\d+$/);
    const redeliver = await second.call('POST', `/webhook-deliveries/${last}/redeliver`);
    expect(redeliver.status).toBe(429);
    // the limit is the person's: the first owner may still send
    expect((await owner.call('POST', `/webhooks/${id}/ping`)).status).toBe(200);
    await owner.call('DELETE', `/webhooks/${id}`);
  });
});
