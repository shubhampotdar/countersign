/**
 * Webhooks (D19): where they may point, how their secret is kept, and what a
 * receiver gets — signed, retried on failure, never sent to a private address
 * unless the operator allows it.
 */
import { createHmac } from 'node:crypto';
import http from 'node:http';
import type { AddressInfo } from 'node:net';
import { afterAll, beforeAll, describe, expect, it } from 'vitest';
import { open } from '../../src/server/secret-box';
import {
  isPrivateAddress,
  resolveTarget,
  SPECIAL_PURPOSE,
  TargetRefused,
} from '../../src/server/webhooks/address';
import { sendDue, RETRY_AFTER_MS } from '../../src/server/webhooks/sender';
import { ErrorBody } from '../../src/shared/api/common';
import { MAX_DELIVERY_ATTEMPTS, MAX_WEBHOOKS } from '../../src/shared/api/webhooks';
import { makeXlsx } from '../helpers';
import {
  ApiClient,
  openTestServices,
  startTestServer,
  type TestServer,
  type TestServices,
  PATIENT_TEST_MS,
} from './harness';

describe('where a webhook may point', () => {
  it('knows private, loopback and link-local addresses, however written', () => {
    for (const address of [
      '127.0.0.1',
      '10.1.2.3',
      '172.20.0.1',
      '192.168.1.1',
      '169.254.169.254',
      '100.64.0.1',
      '0.0.0.0',
      '::1',
      '::',
      '::ffff:127.0.0.1',
      '::ffff:10.0.0.1',
      '::ffff:7f00:1',
      '0:0:0:0:0:ffff:a9fe:a9fe',
      'fd00::1',
      'fe80::1',
      'not an address',
    ])
      expect(isPrivateAddress(address), address).toBe(true);
    for (const address of [
      '8.8.8.8',
      '1.1.1.1',
      '93.184.215.14',
      '2606:4700::1111',
      '::ffff:8.8.8.8',
      '::ffff:808:808',
    ])
      expect(isPrivateAddress(address), address).toBe(false);
  });

  // every special-purpose range in IANA's IPv4 and IPv6 registries, from the one table the check uses
  it.each(SPECIAL_PURPOSE.map((r) => [`${r.address}/${r.prefix} (${r.name})`, r] as const))(
    'refuses %s',
    (_label, range) => {
      expect(isPrivateAddress(range.address), range.address).toBe(true);
      expect(isPrivateAddress(range.inside), range.inside).toBe(true);
    },
  );

  // IPv4-compatible (::a.b.c.d, deprecated) and IPv4-translated (::ffff:0:a.b.c.d, SIIT) forms sit
  // outside 2000::/3, so they are refused whatever IPv4 address they hold; mapped and NAT64 are judged by it
  it.each([
    ['IPv4-compatible, dotted', '::8.8.8.8'],
    ['IPv4-compatible, hex', '::808:808'],
    ['IPv4-translated, dotted', '::ffff:0:8.8.8.8'],
    ['IPv4-translated, hex', '::ffff:0:808:808'],
  ])('refuses the %s form of a public IPv4 address', (_form, address) => {
    expect(isPrivateAddress(address)).toBe(true);
  });

  it('allows only global unicast IPv6 addresses', () => {
    // outside 2000::/3: site-local, segment routing, and what is not yet given out
    for (const address of ['fec0::1', '5f00::1', '4000::1', '1::1', 'e000::1'])
      expect(isPrivateAddress(address), address).toBe(true);
    for (const address of ['192.88.99.1', '3fff::1', '3fff:fff::1'])
      expect(isPrivateAddress(address), address).toBe(true);
    for (const address of ['2a00:1450:4001::1', '2606:4700::1111', '2001:4860::8888'])
      expect(isPrivateAddress(address), address).toBe(false);
  });

  it('judges an IPv6 form that holds an IPv4 address by that address, and refuses transition ranges', async () => {
    for (const address of [
      // IPv4-compatible, IPv4-translated and NAT64 forms of loopback and metadata
      '::127.0.0.1',
      '::7f00:1',
      '::ffff:0:127.0.0.1',
      '::ffff:0:7f00:1',
      '64:ff9b::127.0.0.1',
      '64:ff9b::a9fe:a9fe',
      // 6to4, Teredo and local-use NAT64 reach whatever their gateway does
      '2002:7f00:1::',
      '2002:808:808::1',
      '2001::',
      '2001:0:4136:e378:8000:63bf:3fff:fdd2',
      '64:ff9b:1::a9fe:a9fe',
      '64:ff9b:1::808:808',
      'fe80::1%en0',
    ])
      expect(isPrivateAddress(address), address).toBe(true);
    for (const address of ['::ffff:8.8.8.8', '64:ff9b::8.8.8.8', '2001:4860::8888'])
      expect(isPrivateAddress(address), address).toBe(false);
    for (const url of [
      'http://[::127.0.0.1]/',
      'http://[::ffff:0:127.0.0.1]/',
      'http://[2002:7f00:1::]/',
      'http://[64:ff9b:1::a9fe:a9fe]/',
      'http://[2001::]/',
    ])
      await expect(resolveTarget(url, false), url).rejects.toBeInstanceOf(TargetRefused);
  });

  it('refuses a private address unless allowed, and a URL with a password always', async () => {
    for (const url of [
      'http://127.0.0.1:8080/hook',
      'http://[::1]/hook',
      'http://169.254.169.254/latest/meta-data',
      'http://localhost/hook',
    ])
      await expect(resolveTarget(url, false), url).rejects.toBeInstanceOf(TargetRefused);
    await expect(resolveTarget('http://127.0.0.1:8080/hook', true)).resolves.toEqual({
      address: '127.0.0.1',
      family: 4,
    });
    await expect(resolveTarget('https://user:pw@8.8.8.8/', true)).rejects.toThrow(/password/);
    await expect(resolveTarget('https://no-such-host.invalid/', true)).rejects.toThrow(
      /does not resolve/,
    );
  });
});

describe('a workspace’s webhooks', () => {
  let services: TestServices;
  let server: TestServer;
  let owner: ApiClient;
  let workspaceId = 0;
  let receiver: http.Server;
  let receiverUrl = '';
  /** what the receiver got, and the status it answers next */
  const received: Array<{ headers: http.IncomingHttpHeaders; body: string }> = [];
  let answer = 204;

  beforeAll(async () => {
    services = openTestServices();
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
    receiver = http.createServer((req, res) => {
      let body = '';
      req.on('data', (chunk: Buffer) => (body += chunk.toString('utf8')));
      req.on('end', () => {
        received.push({ headers: req.headers, body });
        if (answer === 302) res.writeHead(302, { location: 'http://8.8.8.8/' });
        else res.writeHead(answer);
        res.end();
      });
    });
    await new Promise<void>((resolve) => receiver.listen(0, '127.0.0.1', resolve));
    receiverUrl = `http://127.0.0.1:${(receiver.address() as AddressInfo).port}/hook`;
  }, PATIENT_TEST_MS);

  afterAll(async () => {
    await new Promise((resolve) => receiver.close(resolve));
    await server.close();
    services.close();
  }, PATIENT_TEST_MS);

  const create = (url: string, events = ['file.created']) =>
    owner.call('POST', `/workspaces/${workspaceId}/webhooks`, { json: { url, events } });

  it('refuses a private address when it is saved, naming the field', async () => {
    services.webhooks.allowPrivate = false;
    const reply = await create(receiverUrl);
    expect(reply.status).toBe(400);
    expect(ErrorBody.parse(reply.json).fields).toEqual([
      { path: 'url', message: expect.stringMatching(/private, loopback or link-local/) },
    ]);
    expect(services.db.webhooks.count(workspaceId)).toBe(0);
  });

  it('shows the secret once, and keeps it sealed', async () => {
    services.webhooks.allowPrivate = true;
    const reply = await create(receiverUrl);
    expect(reply.status).toBe(200);
    const { webhook, secret } = reply.json as { webhook: { id: number }; secret: string };
    expect(secret).toMatch(/^whsec_[\w-]{43}$/);
    const row = services.db.webhooks.get(webhook.id);
    expect(row?.secret).not.toContain(secret.slice(6));
    expect(open(row?.secret ?? '', services.db.instanceKeys.get('secret-box'))).toBe(secret);
    const listed = await owner.call('GET', `/workspaces/${workspaceId}/webhooks`);
    expect(JSON.stringify(listed.json)).not.toContain(secret);
    expect(JSON.stringify(listed.json)).not.toContain(row?.secret);
    // the audit log names the webhook, and never its secret
    const audit = services.db.audit.newest({}, 50);
    expect(JSON.stringify(audit)).toContain('webhook-created');
    expect(JSON.stringify(audit)).not.toContain(secret);
    await owner.call('DELETE', `/webhooks/${webhook.id}`);
  });

  it('allows at most so many webhooks in a workspace', async () => {
    services.webhooks.allowPrivate = true;
    const made: number[] = [];
    for (let i = 0; i < MAX_WEBHOOKS; i++) {
      const reply = await create(`${receiverUrl}/${i}`);
      expect(reply.status).toBe(200);
      made.push((reply.json as { webhook: { id: number } }).webhook.id);
    }
    const over = await create(`${receiverUrl}/over`);
    expect(over.status).toBe(409);
    expect(ErrorBody.parse(over.json).error).toMatch(/at most 20 webhooks/);
    for (const id of made) await owner.call('DELETE', `/webhooks/${id}`);
  });

  it('sends a signed delivery when its event happens, retries a failure and stops in time', async () => {
    services.webhooks.allowPrivate = true;
    const reply = await create(receiverUrl);
    const { webhook, secret } = reply.json as { webhook: { id: number }; secret: string };
    received.length = 0;
    answer = 204;
    await services.wf.addFile(workspaceId, 'Model.xlsx', await makeXlsx({ S: [['a', 1]] }), 'own');
    const settings = { allowPrivate: true };
    expect(await sendDue(services.db, settings, services.log)).toBe(1);
    expect(received).toHaveLength(1);
    const [got] = received;
    expect(got.headers['x-countersign-event']).toBe('file.created');
    // the signature covers the time it was sent, so a delivery replayed later can be told apart
    const sentAt = Number(got.headers['x-countersign-timestamp']);
    expect(Math.abs(sentAt - Date.now() / 1000)).toBeLessThan(60);
    expect(got.headers['x-countersign-signature']).toBe(
      `sha256=${createHmac('sha256', secret).update(`${sentAt}.${got.body}`).digest('hex')}`,
    );
    expect(JSON.parse(got.body)).toMatchObject({
      event: 'file.created',
      workspace: { id: workspaceId },
    });
    const [delivered] = services.db.deliveries.page(webhook.id, Number.MAX_SAFE_INTEGER, 1);
    expect(delivered).toMatchObject({ status: 'delivered', responseStatus: 204, attempts: 1 });

    // a receiver that fails is tried again later, then given up on
    answer = 500;
    const ping = await owner.call('POST', `/webhooks/${webhook.id}/ping`);
    const pingId = (ping.json as { id: number }).id;
    let now = Date.now();
    for (let tries = 1; tries <= MAX_DELIVERY_ATTEMPTS; tries++) {
      expect(await sendDue(services.db, settings, services.log, now), `try ${tries}`).toBe(1);
      const row = services.db.deliveries.get(pingId);
      expect(row?.attempts).toBe(tries);
      if (tries < MAX_DELIVERY_ATTEMPTS) {
        expect(row?.status).toBe('pending');
        expect(Date.parse(row?.nextAttemptAt ?? '') - now).toBe(RETRY_AFTER_MS[tries - 1]);
        // not due before then
        expect(await sendDue(services.db, settings, services.log, now)).toBe(0);
        now += RETRY_AFTER_MS[tries - 1];
      } else {
        expect(row).toMatchObject({
          status: 'failed',
          nextAttemptAt: null,
          error: 'The receiver answered 500.',
        });
      }
    }
    await owner.call('DELETE', `/webhooks/${webhook.id}`);
  });

  it('does not follow a redirect, and refuses at sending an address no longer allowed', async () => {
    services.webhooks.allowPrivate = true;
    const reply = await create(receiverUrl);
    const { webhook } = reply.json as { webhook: { id: number } };
    answer = 302;
    received.length = 0;
    const first = (await owner.call('POST', `/webhooks/${webhook.id}/ping`)).json as { id: number };
    await sendDue(services.db, { allowPrivate: true }, services.log);
    expect(received).toHaveLength(1);
    expect(services.db.deliveries.get(first.id)).toMatchObject({
      status: 'pending',
      responseStatus: 302,
      error: 'The receiver answered with a redirect, which is not followed.',
    });

    // the operator turns private addresses off: what is queued is not sent there
    received.length = 0;
    const second = (await owner.call('POST', `/webhooks/${webhook.id}/ping`)).json as {
      id: number;
    };
    await sendDue(services.db, { allowPrivate: false }, services.log, Date.now() + 2 * 60_000);
    expect(received).toHaveLength(0);
    expect(services.db.deliveries.get(second.id)).toMatchObject({
      status: 'failed',
      error: expect.stringMatching(/private, loopback or link-local/),
    });
    await owner.call('DELETE', `/webhooks/${webhook.id}`);
  });
});
