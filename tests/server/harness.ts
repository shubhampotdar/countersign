/**
 * The server as the tests use it: an in-memory database, a blob store in a
 * temporary folder, a logger that keeps its lines, and the HTTP app on a
 * free port with every response checked against its schema.
 */
import { mkdtempSync, rmSync } from 'node:fs';
import type { Server } from 'node:http';
import { tmpdir } from 'node:os';
import path from 'node:path';
import type { EndpointSpec } from '../../src/shared/api/endpoint';
import { createApp } from '../../src/server/app';
import { DiskBlobStore } from '../../src/server/blobs/disk-blob-store';
import { Db } from '../../src/server/db';
import type { UserRow } from '../../src/server/db/tables/users';
import { createLogger, type Logger } from '../../src/server/log';
import type { Services } from '../../src/server/services';
import { Workflow } from '../../src/server/workflow';

export interface TestServices extends Services {
  log: Logger;
  /** every log line written, parsed */
  lines: Array<Record<string, unknown>>;
  /** the temporary folder of the blob store */
  root: string;
  close(): void;
}

export function openTestServices(): TestServices {
  const root = mkdtempSync(path.join(tmpdir(), 'countersign-test-'));
  const db = Db.open(':memory:');
  const blobs = new DiskBlobStore(path.join(root, 'blobs'));
  const lines: Array<Record<string, unknown>> = [];
  const log = createLogger('debug', (line) => lines.push(JSON.parse(line)));
  return {
    db,
    blobs,
    wf: new Workflow(db, blobs, log),
    log,
    lines,
    root,
    close: () => {
      db.close();
      rmSync(root, { recursive: true, force: true });
    },
  };
}

/** Add people; each is [id, name, title]. */
export function addPeople(
  services: Pick<Services, 'db'>,
  people: Array<[string, string, string]>,
): void {
  for (const [id, name, title] of people) {
    const user: UserRow = { id, name, title, team: 'Team', initials: name[0], color: '#000' };
    services.db.users.insert(user);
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
  options: { webDir?: string; examplesDir?: string } = {},
): Promise<TestServer> {
  const reached = new Set<EndpointSpec>();
  const app = createApp({
    config: {
      webDir: options.webDir ?? path.join(services.root, 'no-web-build'),
      maxUploadBytes: 5 * 1024 * 1024,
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
