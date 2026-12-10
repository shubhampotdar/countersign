/**
 * A webhook turned off while a delivery is in flight, on a running server:
 * `serve()` with its own background sender, an event from an upload, a
 * receiver on this machine and every step through the API. The try that was
 * cut off is on the delivery log as tried once and not tried again, and
 * turning the webhook on again sends nothing more
 * (webhook-fairness.test.ts drives the sender by hand for the same rule).
 */
import { mkdtempSync, rmSync } from 'node:fs';
import { createServer, type IncomingMessage, type Server, type ServerResponse } from 'node:http';
import type { AddressInfo } from 'node:net';
import { tmpdir } from 'node:os';
import path from 'node:path';
import { afterAll, beforeAll, expect, it } from 'vitest';
import { Passwords } from '../../src/server/auth/passwords';
import { DATABASE_FILE, Db } from '../../src/server/db';
import { createLogger } from '../../src/server/log';
import { serve } from '../../src/server/serve';
import type { Webhook, WebhookDelivery } from '../../src/shared/api/webhooks';
import { makeXlsx } from '../helpers';
import { ApiClient } from './harness';

let root: string;
let receiver: Server;
let receiverUrl = '';
/** requests the receiver is holding, oldest first */
const holding: Array<ServerResponse> = [];
let arrivals = 0;

/** Settles when the server says it is running. */
class Started {
  running: () => void = () => undefined;
  readonly started = new Promise<void>((resolve) => {
    this.running = resolve;
  });
}

const listening = (server: Server): Promise<number> =>
  new Promise((resolve) =>
    server.listen(0, '127.0.0.1', () => resolve((server.address() as AddressInfo).port)),
  );

beforeAll(async () => {
  root = mkdtempSync(path.join(tmpdir(), 'countersign-live-'));
  receiver = createServer((req: IncomingMessage, res: ServerResponse) => {
    arrivals++;
    req.resume();
    holding.push(res);
  });
  receiverUrl = `http://127.0.0.1:${await listening(receiver)}/hold`;
});

afterAll(async () => {
  for (const res of holding) res.destroy();
  await new Promise<void>((resolve) => receiver.close(() => resolve()));
  rmSync(root, { recursive: true, force: true });
});

it(
  'records the try a turned-off webhook cut short as tried once, and sends nothing more',
  { timeout: 30_000 },
  async () => {
    // an administrator who can sign in, made before the server starts
    const db = Db.open(path.join(root, DATABASE_FILE));
    db.users.insertAccount({
      id: 'ada',
      name: 'Ada Admin',
      title: '',
      team: '',
      initials: 'AA',
      color: '#000',
      email: 'ada@example.com',
      role: 'admin',
      passwordHash: await new Passwords().hash('a long password'),
    });
    db.close();

    const free = createServer();
    const port = await listening(free);
    await new Promise<void>((resolve) => free.close(() => resolve()));
    const { started, running } = new Started();
    const stop = new AbortController();
    const served = serve({
      env: {
        COUNTERSIGN_DIST: path.join(root, 'no-web'),
        COUNTERSIGN_DATA: root,
        COUNTERSIGN_PORT: String(port),
        COUNTERSIGN_WEBHOOKS_ALLOW_PRIVATE: 'true',
        COUNTERSIGN_LOG_LEVEL: 'info',
      },
      log: createLogger('info', (line) => {
        if (line.includes('is running')) running();
      }),
      signal: stop.signal,
    });
    await Promise.race([started, served]);

    try {
      const ada = new ApiClient({ api: `http://127.0.0.1:${port}/api`, host: undefined });
      const signedIn = await ada.call('POST', '/auth/sign-in', {
        json: { email: 'ada@example.com', password: 'a long password' },
      });
      expect(signedIn.status).toBe(200);
      const ws = await ada.call('POST', '/workspaces', { json: { name: 'Deals' } });
      const workspaceId = (ws.json as { id: number }).id;
      const made = await ada.call('POST', `/workspaces/${workspaceId}/webhooks`, {
        json: { url: receiverUrl, events: ['file.created'] },
      });
      expect(made.status, JSON.stringify(made.json)).toBe(200);
      const hook = (made.json as { webhook: Webhook }).webhook;

      // an upload sends file.created; the receiver holds it
      const form = new FormData();
      form.append('file', new Blob([new Uint8Array(await makeXlsx({ S: [[1]] }))]), 'Book.xlsx');
      expect((await ada.call('POST', `/workspaces/${workspaceId}/files`, { form })).status).toBe(
        200,
      );
      await expect.poll(() => holding.length, { timeout: 15_000, interval: 50 }).toBe(1);

      // turned off while it is in flight, then the receiver answers
      const off = await ada.call('PATCH', `/webhooks/${hook.id}`, {
        json: { revision: hook.revision, active: false },
      });
      expect(off.status, JSON.stringify(off.json)).toBe(200);
      holding.shift()?.writeHead(500).end();

      const deliveries = async (): Promise<WebhookDelivery[]> =>
        (
          (await ada.call('GET', `/webhooks/${hook.id}/deliveries`)).json as {
            items: WebhookDelivery[];
          }
        ).items;
      await expect
        .poll(async () => (await deliveries())[0]?.status, { timeout: 10_000, interval: 100 })
        .toBe('failed');
      const [cutOff] = await deliveries();
      expect(cutOff).toMatchObject({ event: 'file.created', attempts: 1, responseStatus: 500 });
      expect(cutOff.error).toMatch(
        /^.+\. The webhook was turned off while this was being sent, so it is not tried again\.$/,
      );

      // on again: nothing waits, so nothing is sent, through the sender's next passes
      const on = await ada.call('PATCH', `/webhooks/${hook.id}`, {
        json: { revision: (off.json as Webhook).revision, active: true },
      });
      expect(on.status, JSON.stringify(on.json)).toBe(200);
      const before = arrivals;
      await new Promise((resolve) => setTimeout(resolve, 6_000));
      expect(arrivals).toBe(before);
      expect(await deliveries()).toHaveLength(1);
    } finally {
      stop.abort();
      await served;
    }
  },
);
