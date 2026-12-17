/**
 * A long document's answers are as long as its paragraphs, not its file: a .docx is a zip, and
 * thousands of paragraphs of like wording pack into a few tens of kilobytes. So every JSON
 * answer of some size goes compressed to a client that accepts it, and plain to one that does
 * not; a small answer goes plain to everyone.
 */
import { readFileSync } from 'node:fs';
import { request } from 'node:http';
import { gunzipSync } from 'node:zlib';
import { afterAll, beforeAll, expect, it } from 'vitest';
import { COMPRESS_FROM } from '../../src/server/http/compress';
import {
  ApiClient,
  openTestServices,
  startTestServer,
  type TestServer,
  type TestServices,
  PATIENT_TEST_MS,
} from './harness';

let s: TestServices;
let server: TestServer;
let ana: ApiClient;
let ws = 0;
/** the long document's version, made by the first test */
let long = 0;

beforeAll(async () => {
  s = openTestServices();
  s.db.users.insertAccount({
    id: 'ana',
    name: 'Ana',
    title: '',
    team: '',
    initials: 'A',
    color: '#000',
    email: 'ana@example.com',
    role: 'member',
    passwordHash: await s.identity.passwords.hash('a long password'),
  });
  ws = s.wf.createWorkspace('W', '', { members: { ana: 'owner' } }).id;
  server = await startTestServer(s);
  ana = new ApiClient(server);
  await ana.call('POST', '/auth/sign-in', {
    json: { email: 'ana@example.com', password: 'a long password' },
  });
}, PATIENT_TEST_MS);

afterAll(async () => {
  await server.close();
  await s.close();
}, PATIENT_TEST_MS);

/** GET `path` as Ana, asking for `encoding`: the status, the headers and the bytes as sent. */
function raw(path: string, encoding: string) {
  return new Promise<{ status: number; encoding?: string; vary?: string; bytes: Buffer }>(
    (resolve, reject) => {
      const req = request(
        `${server.api}${path}`,
        { headers: { cookie: ana.cookie ?? '', 'accept-encoding': encoding } },
        (res) => {
          const chunks: Buffer[] = [];
          res.on('data', (c: Buffer) => chunks.push(c));
          res.on('end', () =>
            resolve({
              status: res.statusCode ?? 0,
              encoding: res.headers['content-encoding'],
              vary: res.headers.vary,
              bytes: Buffer.concat(chunks),
            }),
          );
        },
      );
      req.on('error', reject);
      req.end();
    },
  );
}

it('sends a long document’s answer compressed to a client that accepts it, the same JSON', async () => {
  const lease = readFileSync('examples/Office Lease - as sent to tenant.docx');
  const file = await s.wf.addFile(ws, 'Lease.docx', lease, 'ana');
  const draft = s.wf.startDraft(file.id, 'clauses', 'ana');
  const blocks = Array.from({ length: 2000 }, (_, n) => ({
    index: 0,
    op: 'insertAfter' as const,
    text: `Clause ${n}, which says something of its own and goes on for a while, as a paragraph does.`,
  }));
  const version = await s.wf.editDocDraft(draft.id, blocks, 'clauses', 'ana');
  const stored = s.wf.version(version.id).size;
  long = version.id;

  const plain = await raw(`/versions/${version.id}/view`, 'identity');
  expect(plain.status).toBe(200);
  expect(plain.encoding).toBeUndefined();
  // the answer is many times the file: what this test is about
  expect(plain.bytes.length).toBeGreaterThan(10 * stored);

  const packed = await raw(`/versions/${version.id}/view`, 'gzip, deflate, br');
  expect(packed.status).toBe(200);
  expect(packed.encoding).toBe('gzip');
  expect(packed.vary).toMatch(/accept-encoding/i);
  expect(JSON.parse(gunzipSync(packed.bytes).toString('utf8'))).toEqual(
    JSON.parse(plain.bytes.toString('utf8')),
  );
  // compressed, it is about the size of the file again
  expect(packed.bytes.length).toBeLessThan(plain.bytes.length / 8);
  expect(packed.bytes.length).toBeLessThan(3 * stored);
});

it('sends a small answer plain, and a large one plain to a client that does not accept gzip', async () => {
  const small = await raw('/me', 'gzip');
  expect(small.status).toBe(200);
  expect(small.bytes.length).toBeLessThan(COMPRESS_FROM);
  expect(small.encoding).toBeUndefined();
  expect(small.vary ?? '').toMatch(/accept-encoding/i);
  const big = await raw(`/versions/${long}/view`, 'br, gzip;q=0');
  expect(big.encoding).toBeUndefined();
  expect(big.bytes.length).toBeGreaterThan(COMPRESS_FROM);
  expect(() => JSON.parse(big.bytes.toString('utf8'))).not.toThrow();
});
