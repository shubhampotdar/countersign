/**
 * The web app is served even when the checkout sits under a dot-folder (such
 * as ~/.work/), and errors never reach the browser as stack traces.
 */
import { mkdirSync, writeFileSync } from 'node:fs';
import path from 'node:path';
import { afterAll, beforeAll, describe, expect, it } from 'vitest';
import {
  addPeople,
  openTestServices,
  startTestServer,
  type TestServer,
  type TestServices,
  PATIENT_TEST_MS,
} from './harness';

let services: TestServices;
let server: TestServer;

beforeAll(async () => {
  // the demo, so an API request acts as its first sample person without signing in
  services = openTestServices({ demo: true });
  addPeople(services, [['ana', 'Ana', 'Analyst']]);
  services.wf.createWorkspace('Deals', '', { members: { ana: 'owner' } });
  const dist = path.join(services.root, '.hidden-folder', 'app', 'dist', 'web');
  mkdirSync(path.join(dist, 'assets'), { recursive: true });
  writeFileSync(
    path.join(dist, 'index.html'),
    '<!doctype html><title>Countersign test page</title>',
  );
  writeFileSync(path.join(dist, 'assets', 'app.js'), 'console.log(1)');
  server = await startTestServer(services, { webDir: dist });
}, PATIENT_TEST_MS);

afterAll(async () => {
  await server.close();
  services.close();
}, PATIENT_TEST_MS);

describe('serving the web app', () => {
  it('serves the app shell and assets from a path containing a dot-folder', async () => {
    for (const p of ['/', '/cr/22/changes', '/w/2']) {
      const r = await fetch(server.origin + p);
      expect(r.status, p).toBe(200);
      expect(await r.text()).toContain('Countersign test page');
    }
    expect((await fetch(`${server.origin}/assets/app.js`)).status).toBe(200);
  });

  it('answers errors in plain words, never with a stack trace', async () => {
    const r = await fetch(`${server.api}/change-requests/999999`);
    expect(r.status).toBe(404);
    const body = await r.text();
    expect(body).not.toMatch(/\n\s+at /);
    const bad = await fetch(`${server.api}/workspaces/1/settings`, {
      method: 'PATCH',
      headers: { 'content-type': 'application/json' },
      body: '{not json',
    });
    expect(bad.status).toBe(400);
    const text = await bad.text();
    expect(text).not.toMatch(/\n\s+at |SyntaxError|node_modules/);
  });
});
