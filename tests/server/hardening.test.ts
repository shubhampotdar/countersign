/**
 * D15 and D24: the headers every response carries, the host names an
 * instance answers to, no caching of the API, and the health probes.
 */
import { request } from 'node:http';
import { afterAll, beforeAll, describe, expect, it } from 'vitest';
import { allowedHosts } from '../../src/server/http/hardening';
import {
  openTestServices,
  startTestServer,
  type TestServer,
  type TestServices,
  PATIENT_TEST_MS,
} from './harness';

let services: TestServices;
let server: TestServer;

/** A GET naming `host`, which fetch does not let a caller choose. */
function get(
  origin: string,
  path: string,
  host: string,
  extra: Record<string, string> = {},
): Promise<{ status: number; headers: Record<string, unknown> }> {
  return new Promise((resolve, reject) => {
    const req = request(`${origin}${path}`, { headers: { ...extra, host } }, (res) => {
      res.resume();
      res.on('end', () => resolve({ status: res.statusCode ?? 0, headers: res.headers }));
    });
    req.on('error', reject);
    req.end();
  });
}

beforeAll(async () => {
  services = openTestServices();
  server = await startTestServer(services);
}, PATIENT_TEST_MS);

afterAll(async () => {
  await server.close();
  await services.close();
}, PATIENT_TEST_MS);

const forwarded = (value: string) => ({ 'x-forwarded-host': value });

describe('host names', () => {
  it('are the base URL’s, this machine’s on loopback, or any when neither is known', () => {
    expect(allowedHosts({ baseUrl: 'https://countersign.example.com', host: '0.0.0.0' })).toEqual(
      new Set(['countersign.example.com']),
    );
    expect(allowedHosts({ baseUrl: 'http://intranet:8080', host: '127.0.0.1' })).toEqual(
      new Set(['intranet:8080']),
    );
    expect(allowedHosts({ baseUrl: undefined, host: '127.0.0.1' })).toEqual(
      new Set(['localhost', '127.0.0.1', '[::1]']),
    );
    expect(allowedHosts({ baseUrl: undefined, host: '::1' })?.has('[::1]')).toBe(true);
    expect(allowedHosts({ baseUrl: undefined, host: '0.0.0.0' })).toBeNull();
  });

  it('on loopback without a base URL, refuse any other name: a DNS rebinding page’s', async () => {
    const port = new URL(server.origin).port;
    for (const host of [`localhost:${port}`, `127.0.0.1:${port}`, `[::1]:${port}`, 'localhost'])
      expect((await get(server.origin, '/api/instance', host)).status, host).not.toBe(421);
    for (const host of [
      `attacker.example:${port}`,
      'attacker.example',
      `localhost.attacker.example`,
    ])
      expect((await get(server.origin, '/api/instance', host)).status, host).toBe(421);
  });

  it('with a base URL, refuse any host but its own, port included', async () => {
    const site = await startTestServer(services, { baseUrl: 'https://countersign.example.com' });
    try {
      expect((await get(site.origin, '/api/instance', 'countersign.example.com')).status).not.toBe(
        421,
      );
      for (const host of ['localhost', 'countersign.example.com:8443', 'other.example.com'])
        expect((await get(site.origin, '/api/instance', host)).status, host).toBe(421);
      // the probes come by address
      expect((await get(site.origin, '/healthz', '10.0.0.7:4300')).status).toBe(200);
    } finally {
      await site.close();
    }
  });

  it('behind a proxy, go by Host alone, which the client cannot set past the proxy', async () => {
    const site = await startTestServer(services, {
      baseUrl: 'https://countersign.example.com',
      trustProxy: 1,
    });
    try {
      for (const value of ['countersign.example.com', 'countersign.example.com, evil.example'])
        expect(
          (await get(site.origin, '/api/instance', 'evil.example', forwarded(value))).status,
          value,
        ).toBe(421);
      // the default port of the base URL's scheme is the same host
      for (const host of ['countersign.example.com:443', 'COUNTERSIGN.example.com'])
        expect((await get(site.origin, '/api/instance', host)).status, host).not.toBe(421);
      expect((await get(site.origin, '/api/instance', 'countersign.example.com:80')).status).toBe(
        421,
      );
    } finally {
      await site.close();
    }
  });
});

describe('headers', () => {
  it('allow the app’s own scripts only, and no framing', async () => {
    const res = await fetch(`${server.api}/instance`);
    const csp = res.headers.get('content-security-policy') ?? '';
    expect(csp).toContain("default-src 'self'");
    expect(csp).toContain("script-src 'self'");
    expect(csp).toContain("frame-ancestors 'none'");
    expect(csp).not.toContain('unsafe-inline');
    expect(res.headers.get('x-frame-options')).toBe('DENY');
    expect(res.headers.get('x-content-type-options')).toBe('nosniff');
    expect(res.headers.get('x-powered-by')).toBeNull();
  });

  it('keep the API out of every cache', async () => {
    const res = await fetch(`${server.api}/instance`);
    expect(res.headers.get('cache-control')).toBe('no-store');
  });

  it('ask for HTTPS only when the instance is served over it', async () => {
    expect(
      (await fetch(`${server.api}/instance`)).headers.get('strict-transport-security'),
    ).toBeNull();
    const site = await startTestServer(services, { baseUrl: 'https://countersign.example.com' });
    try {
      const res = await fetch(`${site.api}/instance`, {
        headers: { 'x-forwarded-host': 'countersign.example.com' },
      });
      expect(res.headers.get('strict-transport-security')).toBe('max-age=31536000');
    } finally {
      await site.close();
    }
  });
});

describe('probes', () => {
  it('say the server is alive and ready, with no sign-in', async () => {
    const live = await fetch(`${server.origin}/healthz`);
    expect(live.status).toBe(200);
    expect(await live.json()).toEqual({ status: 'ok' });
    const ready = await fetch(`${server.origin}/readyz`);
    expect(ready.status).toBe(200);
    expect(ready.headers.get('cache-control')).toBe('no-store');
  });

  it('turn traffic away while the server shuts down', async () => {
    const site = await startTestServer(services, { draining: () => true });
    try {
      const ready = await fetch(`${site.origin}/readyz`);
      expect(ready.status).toBe(503);
      expect(await ready.json()).toEqual({ status: 'unavailable', reason: 'shutting down' });
      expect((await fetch(`${site.origin}/healthz`)).status).toBe(200);
    } finally {
      await site.close();
    }
  });
});
