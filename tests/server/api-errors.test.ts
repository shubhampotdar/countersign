/**
 * Every failure under /api is answered as JSON `{ error }` with a status
 * that says whose fault it was, and never with server internals.
 */
import { mkdtempSync, rmSync } from 'node:fs';
import type { Server } from 'node:http';
import os from 'node:os';
import path from 'node:path';
import { afterAll, beforeAll, describe, expect, it } from 'vitest';

let server: Server;
let base = '';
let root = '';

beforeAll(async () => {
  root = mkdtempSync(path.join(os.tmpdir(), 'countersign-api-'));
  process.env.COUNTERSIGN_DATA = path.join(root, 'data');
  process.env.COUNTERSIGN_DIST = path.join(root, 'no-web-build');
  const { createApp } = await import('../../src/server/index');
  const { app, wf } = createApp();
  wf.db.run(
    "INSERT INTO users (id, name, title, team, initials, color) VALUES ('ana', 'Ana', 'Analyst', 'Deals', 'A', '#000')",
  );
  await new Promise<void>((resolve) => {
    server = app.listen(0, () => resolve());
  });
  const addr = server.address();
  base = `http://127.0.0.1:${typeof addr === 'object' && addr ? addr.port : 0}/api`;
});

afterAll(() => {
  server?.close();
  rmSync(root, { recursive: true, force: true });
});

async function call(
  method: string,
  url: string,
  body?: string,
): Promise<{ status: number; json: unknown }> {
  const res = await fetch(base + url, {
    method,
    headers: { 'content-type': 'application/json' },
    body,
  });
  expect(res.headers.get('content-type')).toMatch(/application\/json/);
  return { status: res.status, json: await res.json() };
}

describe('API errors', () => {
  it('answers a missing record with 404', async () => {
    expect(await call('GET', '/change-requests/41')).toEqual({
      status: 404,
      json: { error: 'Change request not found' },
    });
  });

  it('answers a malformed id with 400 before touching the database', async () => {
    expect(await call('GET', '/files/abc')).toEqual({ status: 400, json: { error: 'Bad id' } });
  });

  it('answers malformed JSON with 400 and no parser details', async () => {
    const { status, json } = await call('POST', '/change-requests/1/comments', '{not json');
    expect(status).toBe(400);
    expect(json).toEqual({ error: 'The request body is not valid JSON.' });
  });

  it('answers a body of the wrong shape with 400 naming the field', async () => {
    const { status, json } = await call(
      'PUT',
      '/change-requests/1/reviewers',
      JSON.stringify({ reviewers: 'ana' }),
    );
    expect(status).toBe(400);
    expect(json).toEqual({ error: 'reviewers must be a list of text values' });
  });

  it('answers an unknown API path with 404 rather than the web app', async () => {
    const { status, json } = await call('GET', '/no-such-thing');
    expect(status).toBe(404);
    expect(json).toEqual({ error: 'No API route for GET /no-such-thing' });
  });
});
