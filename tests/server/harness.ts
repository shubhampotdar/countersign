/**
 * The server as the tests use it: an in-memory database, a blob store in a
 * temporary folder, a logger that keeps its lines, password hashing cheap
 * enough to run hundreds of times, and the HTTP app on a free port with
 * every response checked against its schema. `ApiClient` calls it the way a
 * browser or a script would, keeping its session cookie.
 */
import { request as httpRequest } from 'node:http';
import { mkdtempSync, rmSync } from 'node:fs';
import type { Server } from 'node:http';
import { tmpdir } from 'node:os';
import path from 'node:path';
import { DEFAULT_LIMITS } from '../../src/engine/common/limits';
import type { EndpointSpec } from '../../src/shared/api/endpoint';
import { ACTING_AS_HEADER, USER_HEADER } from '../../src/shared/api/common';
import { createApp } from '../../src/server/app';
import type { IdentitySettings } from '../../src/server/auth/core';
import { Passwords } from '../../src/server/auth/passwords';
import { DiskBlobStore } from '../../src/server/blobs/disk-blob-store';
import { Db } from '../../src/server/db';
import { makeDemoDatabase } from '../../src/server/demo/data';
import type { UserRow } from '../../src/server/db/tables/users';
import { createLogger, type Logger } from '../../src/server/log';
import { openIdentity, type Services } from '../../src/server/services';
import { InlineWork } from '../../src/server/work/inline';
import type { EngineWork } from '../../src/server/work/engine-work';
import { EnginePool, type PoolSettings } from '../../src/server/work/pool';
import { idleWebhooks } from '../../src/server/background';
import { startNotifying } from '../../src/server/notify/notifications';
import { startDispatching } from '../../src/server/webhooks/dispatch';
import { Workflow } from '../../src/server/workflow';

export interface TestServices extends Services {
  log: Logger;
  /** every log line written, parsed */
  lines: Array<Record<string, unknown>>;
  /** the temporary folder of the blob store */
  root: string;
  /** Close the database and delete the folder, at once: the promise is there to match Services. */
  close(): Promise<void>;
}

const DAY_MS = 24 * 60 * 60 * 1000;

/** scrypt at 2^10 instead of 2^17: the same code, a thousandth of the work. */
export const CHEAP_PASSWORDS = { N: 2 ** 10, r: 8, p: 1 };

/**
 * How long a test waits for something that is sure to happen (`vi.waitFor`,
 * `expect.poll`): long enough for a loaded machine, so only a real hang fails.
 * vitest's own default gives up after a second. Tests that wait with it give
 * themselves PATIENT_TEST_MS.
 */
export const PATIENT = { timeout: 20_000, interval: 25 };
export const PATIENT_TEST_MS = 60_000;

/**
 * `demo`: the demo (D9), as `npm run demo` runs it, on a database marked as
 * the demo's; otherwise an installation with accounts.
 */
export function openTestServices(
  settings: Partial<IdentitySettings> = {},
  /** run tasks in a real pool of workers, with these settings, instead of in this thread */
  pool?: Partial<PoolSettings>,
): TestServices {
  const root = mkdtempSync(path.join(tmpdir(), 'countersign-test-'));
  const db = Db.open(':memory:');
  if (settings.demo) makeDemoDatabase(db);
  const blobDir = path.join(root, 'blobs');
  const blobs = new DiskBlobStore(blobDir);
  const lines: Array<Record<string, unknown>> = [];
  const log = createLogger('debug', (line) => lines.push(JSON.parse(line)));
  const identity = openIdentity(
    db,
    { sessionIdleMs: 14 * DAY_MS, sessionMaxMs: 30 * DAY_MS, demo: false, ...settings },
    new Passwords(CHEAP_PASSWORDS),
  );
  const workerSettings = {
    blobDir,
    limits: DEFAULT_LIMITS,
    modelCacheBytes: 64 * 1024 * 1024,
    demo: settings.demo ?? false,
  };
  // tasks run in the test's own thread, through the same structured clone a worker's would
  const engine: EngineWork = pool
    ? new EnginePool(
        {
          ...workerSettings,
          workers: 1,
          heapMb: 1536,
          taskTimeoutMs: 60_000,
          taskQueue: 8,
          tasksPerPerson: 4,
          ...pool,
        },
        log,
      )
    : new InlineWork(workerSettings);
  const wf = new Workflow(db, blobs, log, engine);
  const webhooks = idleWebhooks();
  // as the server does: notifications written and deliveries queued with each event; nothing sent
  const listen = wf.records.listen.bind(wf.records);
  const stopListening = [
    startNotifying(db, listen, { email: settings.email === true, origin: 'http://localhost' }, log),
    startDispatching(db, listen, null, () => webhooks.wake(), log),
  ];
  return {
    db,
    blobs,
    engine,
    wf,
    identity,
    webhooks,
    log,
    lines,
    root,
    close: () => {
      for (const stop of stopListening) stop();
      db.close();
      rmSync(root, { recursive: true, force: true });
      return engine.close();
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
  /** the host the visitor asked for: the base URL's, which the proxy in front passes on */
  host?: string;
  close(): Promise<void>;
}

export async function startTestServer(
  services: TestServices,
  options: {
    webDir?: string;
    examplesDir?: string;
    baseUrl?: string;
    trustProxy?: number;
    draining?: () => boolean;
    /** check every JSON answer against its schema, as tests do unless told otherwise; off in production */
    checkResponses?: boolean;
  } = {},
): Promise<TestServer> {
  const reached = new Set<EndpointSpec>();
  const app = createApp({
    config: {
      webDir: options.webDir ?? path.join(services.root, 'no-web-build'),
      maxUploadBytes: 5 * 1024 * 1024,
      baseUrl: options.baseUrl,
      // with a base URL, the server sits behind one proxy, which says which host was asked for
      trustProxy: options.trustProxy ?? (options.baseUrl ? 1 : 0),
      host: '127.0.0.1',
    },
    services,
    log: services.log,
    examplesDir: options.examplesDir ?? path.join(services.root, 'no-examples'),
    checkResponses: options.checkResponses ?? true,
    onRoute: (endpoint) => reached.add(endpoint),
    draining: options.draining,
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
    host: options.baseUrl && new URL(options.baseUrl).host,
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
  /** a multipart form, or a body sent as it is (with its content-type in `headers`) */
  form?: FormData | string;
  headers?: Record<string, string>;
  /** to go away before the answer, as a client that gives up does (only without `host`) */
  signal?: AbortSignal;
}

/**
 * Calls the API as one browser, or one script, would: it keeps the session
 * cookie the server sets, and sends what `headers` says with every call (an
 * API token, an Origin).
 */
/**
 * fetch, except that a server with a base URL is sent its Host, as a proxy
 * passes it on: fetch does not let a caller choose the Host header.
 */
async function send(
  server: Pick<TestServer, 'host'>,
  url: string,
  init: {
    method: string;
    headers: Record<string, string>;
    body?: string | FormData;
    signal?: AbortSignal;
  },
): Promise<Response> {
  if (!server.host) return fetch(url, init);
  // let fetch's Request write the body (a multipart form, its boundary), then send it by hand
  const prepared = new Request(url, init);
  const bytes = init.body === undefined ? undefined : Buffer.from(await prepared.arrayBuffer());
  const headers: Record<string, string> = Object.fromEntries(prepared.headers);
  headers.host = server.host;
  if (bytes) headers['content-length'] = String(bytes.length);
  return new Promise((resolve, reject) => {
    const req = httpRequest(url, { method: init.method, headers }, (res) => {
      const chunks: Buffer[] = [];
      res.on('data', (chunk: Buffer) => chunks.push(chunk));
      res.on('end', () => {
        const out = new Headers();
        for (const [name, value] of Object.entries(res.headers))
          for (const one of [value ?? []].flat()) out.append(name, String(one));
        const status = res.statusCode ?? 0;
        const empty = status === 204 || status === 304;
        resolve(new Response(empty ? null : Buffer.concat(chunks), { status, headers: out }));
      });
    });
    req.on('error', reject);
    req.end(bytes);
  });
}

export class ApiClient {
  /** the session cookie, as `name=value`, when one is set */
  cookie: string | undefined;
  /**
   * Who the server last said it answered (`Countersign-User`), under which
   * cookie: sent back as `Countersign-Acting-As` while the cookie is the same,
   * as the web app sends who its tab shows. A test that sets the cookie itself
   * sends no header until an answer names someone; one that sends the header
   * itself (or `''`, for none) decides.
   */
  private shows: { userId: string; cookie: string | undefined } | undefined;

  constructor(
    readonly server: Pick<TestServer, 'api' | 'host'>,
    readonly headers: Record<string, string> = {},
  ) {}

  async call(method: string, url: string, options: CallOptions = {}): Promise<Reply> {
    const headers: Record<string, string> = { ...this.headers, ...options.headers };
    if (this.cookie) headers.cookie = this.cookie;
    if (!(ACTING_AS_HEADER in headers) && this.shows && this.shows.cookie === this.cookie)
      headers[ACTING_AS_HEADER] = this.shows.userId;
    if (headers[ACTING_AS_HEADER] === '') delete headers[ACTING_AS_HEADER];
    let body: string | FormData | undefined = options.form;
    if (options.json !== undefined) {
      headers['content-type'] = 'application/json';
      body = JSON.stringify(options.json);
    }
    const res = await send(this.server, this.server.api + url, {
      method,
      headers,
      body,
      signal: options.signal,
    });
    for (const line of res.headers.getSetCookie()) {
      const pair = line.split(';')[0];
      const value = pair.slice(pair.indexOf('=') + 1);
      this.cookie = value ? pair : undefined;
    }
    const answeredFor = res.headers.get(USER_HEADER);
    this.shows = answeredFor ? { userId: answeredFor, cookie: this.cookie } : undefined;
    const bytes = Buffer.from(await res.arrayBuffer());
    const isJson = res.headers.get('content-type')?.includes('application/json');
    return {
      status: res.status,
      headers: res.headers,
      // an answer to HEAD has no body, whatever its type
      json: isJson && bytes.length > 0 ? JSON.parse(bytes.toString('utf8')) : undefined,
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

/**
 * What a page showed, as a write pinned to it names it (act-on-shown.test.ts):
 * read from the database as it is now, so the write is not stale.
 */
export const shown = {
  settings: (s: TestServices, workspaceId: number | string): { settingsRevision: number } => ({
    settingsRevision: s.wf.workspace(Number(workspaceId)).settingsRevision,
  }),
  reviewers: (s: TestServices, crId: number | string): { shownReviewers: string[] } => ({
    shownReviewers: s.db.reviewers.of(Number(crId)),
  }),
  defaultReviewers: (s: TestServices, fileId: number | string): { shownReviewers: string[] } => ({
    shownReviewers: s.db.defaultReviewers.of(Number(fileId)),
  }),
  webhook: (s: TestServices, id: number | string): { revision: number } => ({
    revision: s.db.webhooks.get(Number(id))?.revision ?? 0,
  }),
  merge: (
    s: TestServices,
    crId: number | string,
  ): { mainVersionId: number; draftVersionId: number } => {
    const cr = s.wf.cr(Number(crId));
    return {
      mainVersionId: s.wf.file(cr.fileId).mainVersionId,
      draftVersionId: s.wf.draft(cr.draftId).headVersionId,
    };
  },
};
