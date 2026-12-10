/**
 * D3: uploads are streamed to the staging folder and hashed on the way, read
 * by the engine there, and adopted into the store only once they are known to
 * be readable. Real files from other projects go through the real route, and
 * nothing a request stages outlives it.
 */
import { existsSync, readdirSync, readFileSync } from 'node:fs';
import path from 'node:path';
import { afterAll, beforeAll, describe, expect, it } from 'vitest';
import type { FileRecord } from '../../src/shared/api/records';
import {
  addPeople,
  ApiClient,
  openTestServices,
  startTestServer,
  type TestServer,
  type TestServices,
} from './harness';

const REAL = path.resolve('tests/fixtures/real');

let services: TestServices;
let server: TestServer;
let client: ApiClient;
let workspaceId = 0;

function form(fields: Record<string, [bytes: Uint8Array, name: string]>): FormData {
  const data = new FormData();
  for (const [field, [bytes, name]] of Object.entries(fields))
    data.append(field, new Blob([new Uint8Array(bytes)]), name);
  return data;
}

const real = (file: string): Uint8Array => readFileSync(path.join(REAL, file));

/** What is in the staging folder: anything there after a request ended was left behind. */
const staged = (): string[] => {
  const dir = path.join(services.root, 'blobs', 'staging');
  return existsSync(dir) ? readdirSync(dir) : [];
};

/** The hashes of every stored file. */
async function stored(): Promise<string[]> {
  const hashes: string[] = [];
  for await (const blob of services.blobs.list()) hashes.push(blob.hash);
  return hashes.toSorted();
}

beforeAll(async () => {
  services = openTestServices({ demo: true });
  addPeople(services, [['ana', 'Ana', 'Analyst']]);
  workspaceId = services.wf.createWorkspace('Deals', '', { members: { ana: 'owner' } }).id;
  server = await startTestServer(services);
  client = new ApiClient(server);
});

afterAll(async () => {
  await server.close();
  await services.close();
});

describe('uploads', () => {
  it('store real files of every kind, and the stored bytes are the uploaded ones', async () => {
    for (const file of [
      'xlsx/ExcelPivotTableSample.xlsx',
      'xlsx/WithThreeCharts.xlsx',
      'docx/bug56075-changeTracking_on.docx',
    ]) {
      const bytes = real(file);
      const reply = await client.call('POST', `/workspaces/${workspaceId}/files`, {
        form: form({ file: [bytes, path.basename(file)] }),
      });
      expect(reply.status, `${file}: ${JSON.stringify(reply.json)}`).toBe(200);
      const record = reply.json as FileRecord;
      const version = services.wf.version(record.mainVersionId);
      expect(version.size, file).toBe(bytes.length);
      expect(Buffer.from(await services.blobs.get(version.blob)).equals(bytes), file).toBe(true);
      // and the engine reads it from the store
      const view = await client.call('GET', `/versions/${version.id}/view`);
      expect(view.status, file).toBe(200);
    }
    expect(staged()).toEqual([]);
  });

  it('refuse an unreadable file without storing it or leaving it staged', async () => {
    const before = await stored();
    const reply = await client.call('POST', `/workspaces/${workspaceId}/files`, {
      form: form({ file: [new TextEncoder().encode('not a zip at all'), 'Broken.xlsx'] }),
    });
    expect(reply.status).toBe(400);
    expect(await stored()).toEqual(before);
    expect(staged()).toEqual([]);
  });

  it('compare two real files without storing either', async () => {
    const before = await stored();
    const reply = await client.call('POST', '/compare', {
      form: form({
        a: [real('docx/bug56075-changeTracking_on.docx'), 'a.docx'],
        b: [real('docx/delins.docx'), 'b.docx'],
      }),
    });
    expect(reply.status, JSON.stringify(reply.json)).toBe(200);
    expect(reply.json).toMatchObject({ kind: 'docx', names: { a: 'a.docx', b: 'b.docx' } });
    expect(await stored()).toEqual(before);
    expect(staged()).toEqual([]);
  });

  it('are limited per address for the stateless compare, before the body is read', async () => {
    const limit = services.identity.limits.compare;
    // use up what is left of this address's allowance
    expect(() => {
      for (;;) limit.take('127.0.0.1');
    }).toThrow('Too many comparisons');
    const reply = await client.call('POST', '/compare', {
      form: form({
        a: [real('xlsx/WithThreeCharts.xlsx'), 'a.xlsx'],
        b: [real('xlsx/WithThreeCharts.xlsx'), 'b.xlsx'],
      }),
    });
    expect(reply.status).toBe(429);
    expect(staged()).toEqual([]);
  });

  it('delete what was staged of an upload refused before its handler ran', async () => {
    const file = await services.wf.addFile(
      workspaceId,
      'Refused.xlsx',
      Buffer.from(real('xlsx/WithThreeCharts.xlsx')),
      'ana',
    );
    const draft = services.wf.startDraft(file.id, 'Refused', 'ana');
    const data = form({ file: [real('xlsx/WithThreeCharts.xlsx'), 'Refused.xlsx'] });
    data.append('message', 'x');
    // read in full, then refused: the version it names is not a number
    data.append('headVersionId', 'not a version');
    const reply = await client.call('POST', `/drafts/${draft.id}/versions`, { form: data });
    expect(reply.status).toBe(400);
    for (let i = 0; i < 50 && staged().length > 0; i++) await new Promise((r) => setTimeout(r, 20));
    expect(staged()).toEqual([]);
  });
});
