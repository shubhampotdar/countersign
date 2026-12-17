/**
 * The limits on attempts (D5): what they count, by what key, and that they
 * hold a bounded amount of memory however many addresses come at them.
 */
import { afterEach, beforeEach, describe, expect, it } from 'vitest';
import { createAccount, createPasswordReset } from '../../src/server/auth/accounts';
import { addressKey, RateLimit } from '../../src/server/auth/rate-limit';
import {
  ApiClient,
  openTestServices,
  startTestServer,
  type TestServer,
  type TestServices,
  PATIENT_TEST_MS,
} from './harness';

describe('a limit’s memory', () => {
  it('holds at most 10,000 keys, dropping the oldest, and stays quick when full', () => {
    const limit = new RateLimit(30, 15 * 60_000, 'Too many');
    const started = performance.now();
    for (let i = 0; i < 100_000; i++) limit.take(`2001:db8::${i.toString(16)}`);
    // tens of milliseconds; a look over every key on each attempt would take far longer
    expect(performance.now() - started).toBeLessThan(5_000);
    expect(limit.size).toBeLessThanOrEqual(10_000);
    expect(limit.size).toBeGreaterThan(9_000);
    // the newest are kept, with their counts
    for (let i = 0; i < 29; i++) limit.take('2001:db8::1869f');
    expect(() => limit.take('2001:db8::1869f')).toThrow(/Too many/);
  });

  it('forgets ended windows when swept, not on each attempt', () => {
    let now = 0;
    const limit = new RateLimit(1, 1000, 'Too many', () => now);
    limit.take('a');
    limit.take('b');
    now = 1000;
    limit.take('c');
    expect(limit.size).toBe(3);
    limit.sweep();
    expect(limit.size).toBe(1);
  });
});

describe('the key of an address', () => {
  it('is the address for IPv4, and the /64 for IPv6, however it is written', () => {
    expect(addressKey('203.0.113.9')).toBe('203.0.113.9');
    expect(addressKey('::ffff:203.0.113.9')).toBe('203.0.113.9');
    const one = addressKey('2001:db8:1:2:aaaa::1');
    expect(one).toBe('2001:db8:1:2::/64');
    expect(addressKey('2001:0DB8:0001:0002:bbbb:cccc:dddd:eeee')).toBe(one);
    expect(addressKey('2001:db8:1:3::1')).not.toBe(one);
    expect(addressKey('2001:db8::1')).toBe('2001:db8:0:0::/64');
    expect(addressKey('fe80::1%en0')).toBe('fe80:0:0:0::/64');
  });
});

describe('sign-in attempts', () => {
  let services: TestServices;
  let server: TestServer;
  const OWNER = { email: 'owner@example.com', password: 'the owner password' };

  beforeEach(async () => {
    services = openTestServices();
    // one proxy in front, which says who the client is
    server = await startTestServer(services, { trustProxy: 1 });
    await createAccount(services.identity, { name: 'Owner', role: 'admin', ...OWNER });
  }, PATIENT_TEST_MS);

  afterEach(async () => {
    await server.close();
    services.close();
  }, PATIENT_TEST_MS);

  const from = (address: string, json: unknown) =>
    new ApiClient(server).call('POST', '/auth/sign-in', {
      json,
      headers: { 'x-forwarded-for': address },
    });
  const wrong = (address: string, email = OWNER.email) =>
    from(address, { email, password: 'a wrong password' });

  it('from one address cannot lock the owner out: they count per account and address', async () => {
    for (let i = 0; i < 10; i++) expect((await wrong('198.51.100.1')).status).toBe(401);
    expect((await wrong('198.51.100.1')).status).toBe(429);
    expect((await from('203.0.113.7', OWNER)).status).toBe(200);
  });

  it('on one account from many addresses meet a much higher ceiling for the account alone', async () => {
    for (let i = 0; i < 100; i++)
      expect((await wrong(`198.51.100.${i % 20}`)).status, String(i)).toBe(401);
    const owner = await from('203.0.113.7', OWNER);
    expect(owner.status).toBe(429);
    expect(owner.json).toMatchObject({ error: expect.stringMatching(/for this account/) });
  });

  it('from one address on many accounts are limited by the address, an IPv6 /64 as one', async () => {
    for (let i = 0; i < 30; i++)
      expect((await wrong(`2001:db8:1:2::${i}`, `guess${i}@example.com`)).status).toBe(401);
    const next = await wrong('2001:db8:1:2:ffff::1', 'another@example.com');
    expect(next.status).toBe(429);
    expect((await wrong('2001:db8:1:3::1', 'another@example.com')).status).toBe(401);
  });

  it('are counted by the connection’s own address when no proxy is trusted', async () => {
    const direct = await startTestServer(services, { trustProxy: 0 });
    try {
      const attempt = (i: number) =>
        new ApiClient(direct).call('POST', '/auth/sign-in', {
          json: { email: `guess${i}@example.com`, password: 'a wrong password' },
          headers: { 'x-forwarded-for': `198.51.100.${i}` },
        });
      for (let i = 0; i < 30; i++) expect((await attempt(i)).status).toBe(401);
      expect((await attempt(30)).status).toBe(429);
    } finally {
      await direct.close();
    }
  });
});

describe('password-reset links', () => {
  let services: TestServices;
  let server: TestServer;

  beforeEach(async () => {
    services = openTestServices();
    server = await startTestServer(services);
  }, PATIENT_TEST_MS);

  afterEach(async () => {
    await server.close();
    services.close();
  }, PATIENT_TEST_MS);

  it('still work after many requests for one: the two are limited apart', async () => {
    const id = await createAccount(services.identity, {
      name: 'Owner',
      role: 'admin',
      email: 'owner@example.com',
      password: null,
    });
    const browser = new ApiClient(server);
    const ask = () =>
      browser.call('POST', '/auth/password-reset', { json: { email: 'owner@example.com' } });
    for (let i = 0; i < 20; i++) expect((await ask()).status).toBe(409);
    expect((await ask()).status).toBe(429);
    const token = createPasswordReset(services.identity, id, server.origin).link.split('#')[1];
    const used = await browser.call('POST', '/auth/password-reset/complete', {
      json: { token, password: 'a chosen password' },
    });
    expect(used.status).toBe(200);
  });
});
