/**
 * A file the engine will not read is the sender's problem, not the server's:
 * it is refused with the engine's own words (which never quote the file),
 * 413 when it is over a limit and 400 when it is not a readable Office file,
 * wherever it arrives.
 */
import { readFileSync } from 'node:fs';
import JSZip from 'jszip';
import { afterAll, beforeAll, describe, expect, it } from 'vitest';
import { ErrorBody } from '../../src/shared/api/common';
import type { FileRecord } from '../../src/shared/api/records';
import {
  addPeople,
  openTestServices,
  startTestServer,
  type TestServer,
  type TestServices,
  PATIENT_TEST_MS,
} from './harness';

const MODEL = readFileSync('examples/Harbor Way Model - as sent.xlsx');
const NOT_A_ZIP = Buffer.from('Name,Rent\nPine Street,1700\n');
const NOT_AN_OFFICE_FILE = 'This is not an Office file';

let services: TestServices;
let server: TestServer;
let file: FileRecord;
let bomb: Buffer;

/** A workbook-shaped archive whose one part unpacks to more than the engine allows. */
async function zipBomb(): Promise<Buffer> {
  const zip = new JSZip();
  zip.file('[Content_Types].xml', '<?xml version="1.0"?><Types/>');
  zip.file('xl/padding.bin', Buffer.alloc(65 * 1024 * 1024));
  return zip.generateAsync({ type: 'nodebuffer', compression: 'DEFLATE' });
}

function form(field: string, bytes: Buffer, name: string): FormData {
  const body = new FormData();
  body.append(field, new Blob([new Uint8Array(bytes)]), name);
  return body;
}

async function send(path: string, body: FormData): Promise<{ status: number; json: ErrorBody }> {
  const res = await fetch(server.api + path, { method: 'POST', body });
  return { status: res.status, json: ErrorBody.parse(await res.json()) };
}

beforeAll(async () => {
  // the demo, so each request acts as its first sample person without signing in
  services = openTestServices({ demo: true });
  addPeople(services, [['ana', 'Ana', 'Analyst']]);
  const workspace = services.wf.createWorkspace('Deals', '', { members: { ana: 'owner' } });
  server = await startTestServer(services);
  const res = await fetch(`${server.api}/workspaces/${workspace.id}/files`, {
    method: 'POST',
    body: form('file', MODEL, 'Harbor Way Model.xlsx'),
  });
  file = (await res.json()) as FileRecord;
  bomb = await zipBomb();
}, PATIENT_TEST_MS);

afterAll(async () => {
  await server.close();
  services.close();
}, PATIENT_TEST_MS);

describe('refused files', () => {
  it('refuses an upload that is not a zip archive with 400', async () => {
    const refused = await send(
      `/workspaces/${file.workspaceId}/files`,
      form('file', NOT_A_ZIP, 'Rent roll.xlsx'),
    );
    expect(refused.status).toBe(400);
    expect(refused.json.code).toBe('invalid_request');
    expect(refused.json.error).toContain(NOT_AN_OFFICE_FILE);
    expect(refused.json.error).not.toContain('Pine Street');
  });

  it('refuses a file over a limit with 413 and names the limit', async () => {
    const { status, json } = await send(
      `/workspaces/${file.workspaceId}/files`,
      form('file', bomb, 'Bomb.xlsx'),
    );
    expect(status).toBe(413);
    expect(json.code).toBe('too_large');
    expect(json.error).toMatch(/unpacks to 65 MB, more than the limit of 64 MB/);
  });

  it('refuses a returned copy that is not a zip archive with 400', async () => {
    const { status, json } = await send(
      `/files/${file.id}/place`,
      form('file', NOT_A_ZIP, 'Harbor Way Model (returned).xlsx'),
    );
    expect(status).toBe(400);
    expect(json).toMatchObject({ code: 'invalid_request' });
    expect(json.error).toContain(NOT_AN_OFFICE_FILE);
  });

  it('refuses a returned copy over a limit with 413', async () => {
    const { status, json } = await send(`/files/${file.id}/place`, form('file', bomb, 'Copy.xlsx'));
    expect(status).toBe(413);
    expect(json.code).toBe('too_large');
  });

  it('names which file of a comparison it refused', async () => {
    const body = form('a', MODEL, 'Model.xlsx');
    body.append('b', new Blob([new Uint8Array(NOT_A_ZIP)]), 'Lender copy.xlsx');
    const { status, json } = await send('/compare', body);
    expect(status).toBe(400);
    expect(json.error).toMatch(/^“Lender copy\.xlsx”: This is not an Office file/);
  });

  it('logs no refusal as a server failure', () => {
    expect(services.lines.filter((line) => line.level === 'error')).toEqual([]);
  });
});

describe('a file that needs more memory than a task is given', () => {
  it('is refused with 413, saying so, and the server goes on', async () => {
    // a real pool whose workers have 16 MB: the example model cannot be read in that
    const small = openTestServices({ demo: true }, { heapMb: 16 });
    addPeople(small, [['ana', 'Ana', 'Analyst']]);
    const ws = small.wf.createWorkspace('Deals', '', { members: { ana: 'owner' } });
    const site = await startTestServer(small);
    try {
      const res = await fetch(`${site.api}/workspaces/${ws.id}/files`, {
        method: 'POST',
        body: form('file', MODEL, 'Harbor Way Model.xlsx'),
      });
      expect(res.status).toBe(413);
      expect(ErrorBody.parse(await res.json())).toMatchObject({
        code: 'too_large',
        error: expect.stringContaining('more memory than the server gives one task (16 MB)'),
      });
      const instance = await fetch(`${site.api}/instance`);
      expect(instance.status).toBe(200);
    } finally {
      await site.close();
      await small.close();
    }
  });
});
