/**
 * The server as the tests use it: an in-memory database, a blob store in a
 * temporary folder, a logger that keeps its lines, password hashing cheap
 * enough to run hundreds of times, and the HTTP app on a free port with
 * every response checked against its schema. `ApiClient` calls it the way a
 * browser or a script would, keeping its session cookie.
 */
import { mkdtempSync, rmSync } from 'node:fs';
import type { Server } from 'node:http';
import { tmpdir } from 'node:os';
import path from 'node:path';
import type { EndpointSpec } from '../../src/shared/api/endpoint';
import { createApp } from '../../src/server/app';
import type { IdentitySettings } from '../../src/server/auth/core';
import { Passwords } from '../../src/server/auth/passwords';
import { DiskBlobStore } from '../../src/server/blobs/disk-blob-store';
import { Db } from '../../src/server/db';
import { makeDemoDatabase } from '../../src/server/demo/data';
import type { UserRow } from '../../src/server/db/tables/users';
import { createLogger, type Logger } from '../../src/server/log';
import { openIdentity, type Services } from '../../src/server/services';
import { Workflow } from '../../src/server/workflow';

export interface TestServices extends Services {
  log: Logger;
  /** every log line written, parsed */
  lines: Array<Record<string, unknown>>;
  /** the temporary folder of the blob store */
  root: string;
  close(): void;
}

const DAY_MS = 24 * 60 * 60 * 1000;

/** scrypt at 2^10 instead of 2^17: the same code, a thousandth of the work. */
export const CHEAP_PASSWORDS = { N: 2 ** 10, r: 8, p: 1 };

/**
 * `demo`: the demo (D9), as `npm run demo` runs it, on a database marked as
 * the demo's; otherwise an installation with accounts.
 */
export function openTestServices(settings: Partial<IdentitySettings> = {}): TestServices {
  const root = mkdtempSync(path.join(tmpdir(), 'countersign-test-'));
  const db = Db.open(':memory:');
  if (settings.demo) makeDemoDatabase(db);
  const blobs = new DiskBlobStore(path.join(root, 'blobs'));
  const lines: Array<Record<string, unknown>> = [];
  const log = createLogger('debug', (line) => lines.push(JSON.parse(line)));
  const identity = openIdentity(
    db,
    { sessionIdleMs: 14 * DAY_MS, sessionMaxMs: 30 * DAY_MS, demo: false, ...settings },
    new Passwords(CHEAP_PASSWORDS),
  );
  return {
    db,
    blobs,
    wf: new Workflow(db, blobs, log),
    identity,
    log,
    lines,
    root,
    close: () => {
      db.close();
      rmSync(root, { recursive: true, force: true });
    },
  };
}

/** Add people; each is [id, name, title]. In the demo, they are its sample people. */
export function addPeople(
  services: Pick<Services, 'db'>,
  people: Array<[string, string, string]>,
): void {
  const { users, instance } = services.db;
  for (const [id, name, title] of people) {
    const user: UserRow = { id, name, title, team: 'Team', initials: name[0], color: '#000' };
    if (instance.isDemo()) users.insertSample(user);
    else users.insert(user);
  }
}

export interface TestServer {
  /** the API's base URL, ending in /api */
  api: string;
  /** the server's base URL */
  origin: string;
  /** the endpoints handled so far */
  reached: Set<EndpointSpec>;
  close(): Promise<void>;
}

export async function startTestServer(
  services: TestServices,
  options: { webDir?: string; examplesDir?: string; baseUrl?: string; trustProxy?: number } = {},
): Promise<TestServer> {
  const reached = new Set<EndpointSpec>();
  const app = createApp({
    config: {
      webDir: options.webDir ?? path.join(services.root, 'no-web-build'),
      maxUploadBytes: 5 * 1024 * 1024,
      baseUrl: options.baseUrl,
      trustProxy: options.trustProxy ?? 0,
    },
    services,
    log: services.log,
    examplesDir: options.examplesDir ?? path.join(services.root, 'no-examples'),
    checkResponses: true,
    onRoute: (endpoint) => reached.add(endpoint),
  });
  const server = await new Promise<Server>((resolve) => {
    const s = app.listen(0, '127.0.0.1', () => resolve(s));
  });
  const address = server.address();
  const port = typeof address === 'object' && address ? address.port : 0;
  const origin = `http://127.0.0.1:${port}`;
  return {
    api: `${origin}/api`,
    origin,
    reached,
    close: () => new Promise((resolve, reject) => server.close((e) => (e ? reject(e) : resolve()))),
  };
}

export interface Reply {
  status: number;
  headers: Headers;
  json: unknown;
  bytes: Buffer;
}

export interface CallOptions {
  json?: unknown;
  form?: FormData;
  headers?: Record<string, string>;
}

/**
 * Calls the API as one browser, or one script, would: it keeps the session
 * cookie the server sets, and sends what `headers` says with every call (an
 * API token, an Origin).
 */
export class ApiClient {
  /** the session cookie, as `name=value`, when one is set */
  cookie: string | undefined;

  constructor(
    readonly server: Pick<TestServer, 'api'>,
    readonly headers: Record<string, string> = {},
  ) {}

  async call(method: string, url: string, options: CallOptions = {}): Promise<Reply> {
    const headers: Record<string, string> = { ...this.headers, ...options.headers };
    if (this.cookie) headers.cookie = this.cookie;
    let body: string | FormData | undefined = options.form;
    if (options.json !== undefined) {
      headers['content-type'] = 'application/json';
      body = JSON.stringify(options.json);
    }
    const res = await fetch(this.server.api + url, { method, headers, body });
    for (const line of res.headers.getSetCookie()) {
      const pair = line.split(';')[0];
      const value = pair.slice(pair.indexOf('=') + 1);
      this.cookie = value ? pair : undefined;
    }
    const bytes = Buffer.from(await res.arrayBuffer());
    const isJson = res.headers.get('content-type')?.includes('application/json');
    return {
      status: res.status,
      headers: res.headers,
      json: isJson ? JSON.parse(bytes.toString('utf8')) : undefined,
      bytes,
    };
  }

  /** In the demo: become sample person `userId` (the first one when omitted). */
  async demoSignIn(userId?: string): Promise<this> {
    const reply = await this.call('POST', '/demo/sign-in', { json: userId ? { userId } : {} });
    if (reply.status !== 200) throw new Error(`demo sign-in as ${userId}: ${reply.status}`);
    return this;
  }
}
