/**
 * The web app is served even when the checkout sits under a dot-folder (such
 * as ~/.work/), and errors never reach the browser as stack traces.
 */
import { afterAll, beforeAll, describe, expect, it } from 'vitest';
import { mkdirSync, mkdtempSync, rmSync, writeFileSync } from 'node:fs';
import os from 'node:os';
import path from 'node:path';
import type { Server } from 'node:http';

let server: Server;
let base = '';
let root = '';

beforeAll(async () => {
  root = mkdtempSync(path.join(os.tmpdir(), 'countersign-static-'));
  const dist = path.join(root, '.hidden-folder', 'app', 'dist', 'web');
  mkdirSync(path.join(dist, 'assets'), { recursive: true });
  writeFileSync(
    path.join(dist, 'index.html'),
    '<!doctype html><title>Countersign test page</title>',
  );
  writeFileSync(path.join(dist, 'assets', 'app.js'), 'console.log(1)');
  process.env.COUNTERSIGN_DATA = path.join(root, '.hidden-folder', 'data');
  process.env.COUNTERSIGN_DIST = dist;
  const { createApp } = await import('../../src/server/index');
  const { app } = createApp();
  await new Promise<void>((resolve) => {
    server = app.listen(0, () => resolve());
  });
  const addr = server.address();
  base = `http://127.0.0.1:${typeof addr === 'object' && addr ? addr.port : 0}`;
});

afterAll(() => {
  server?.close();
  rmSync(root, { recursive: true, force: true });
});

describe('serving the web app', () => {
  it('serves the app shell and assets from a path containing a dot-folder', async () => {
    for (const p of ['/', '/cr/22/changes', '/w/2']) {
      const r = await fetch(base + p);
      expect(r.status, p).toBe(200);
      expect(await r.text()).toContain('Countersign test page');
    }
    expect((await fetch(`${base}/assets/app.js`)).status).toBe(200);
  });

  it('answers errors in plain words, never with a stack trace', async () => {
    const r = await fetch(`${base}/api/change-requests/999999`);
    expect(r.status).toBe(404);
    const body = await r.text();
    expect(body).not.toMatch(/\n\s+at /);
    const bad = await fetch(`${base}/api/change-requests/1/comments`, {
      method: 'POST',
      headers: { 'content-type': 'application/json' },
      body: '{not json',
    });
    expect(bad.status).toBe(400);
    const text = await bad.text();
    expect(text).not.toMatch(/\n\s+at |SyntaxError|node_modules/);
  });
});
