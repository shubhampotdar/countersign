/**
 * Every route of the API, called over HTTP the way the web app calls it,
 * through one story: add a workbook and a document, draft, edit, open change
 * requests, comment, review, merge, look back through history, and use the
 * demo's sample files. The server checks every JSON response against its
 * schema in the contract (a mismatch fails the call with a 500 that names
 * the field), and the last test proves no route was left out.
 */
import { readFileSync } from 'node:fs';
import path from 'node:path';
import { afterAll, beforeAll, describe, expect, it } from 'vitest';
import { applyEdits } from '../../src/engine/xlsx/write';
import type {
  ChangeRequestRecord,
  DraftRecord,
  FileRecord,
  VersionView,
} from '../../src/shared/api/records';
import type { CommentRecord } from '../../src/shared/api/change-requests';
import type { KeyOutputRecord, PlacedCopy } from '../../src/shared/api/files';
import { apiRoutes } from '../../src/server/api';
import {
  addPeople,
  openTestServices,
  startTestServer,
  type TestServer,
  type TestServices,
} from './harness';

const EXAMPLES = path.resolve('examples');
const MODEL = 'Harbor Way Model - as sent.xlsx';
const MODEL_EDITED = 'Harbor Way Model - edited.xlsx';
const LEASE = 'Office Lease - as sent to tenant.docx';
const XLSX = 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet';

let services: TestServices;
let server: TestServer;
let workspaceId = 0;

beforeAll(async () => {
  services = openTestServices();
  addPeople(services, [
    ['ana', 'Ana', 'Analyst'],
    ['vp', 'Vera', 'Vice President'],
    ['pt', 'Pat', 'Partner'],
  ]);
  workspaceId = services.wf.createWorkspace('Deals', 'Models and leases').id;
  server = await startTestServer(services, { examplesDir: EXAMPLES });
});

afterAll(async () => {
  await server.close();
  services.close();
});

interface Reply {
  status: number;
  headers: Headers;
  json: unknown;
  bytes: Buffer;
}

/** Call the API as `user`; a JSON body or form, and the reply as JSON or bytes. */
async function call(
  method: string,
  url: string,
  options: { json?: unknown; form?: FormData; user?: string } = {},
): Promise<Reply> {
  const headers: Record<string, string> = { 'x-user-id': options.user ?? 'ana' };
  let body: string | FormData | undefined = options.form;
  if (options.json !== undefined) {
    headers['content-type'] = 'application/json';
    body = JSON.stringify(options.json);
  }
  const res = await fetch(server.api + url, { method, headers, body });
  const bytes = Buffer.from(await res.arrayBuffer());
  const isJson = res.headers.get('content-type')?.includes('application/json');
  return {
    status: res.status,
    headers: res.headers,
    json: isJson ? JSON.parse(bytes.toString()) : null,
    bytes,
  };
}

/** A successful call's JSON, or a failure that shows what the server said. */
async function ok<T>(
  method: string,
  url: string,
  options?: Parameters<typeof call>[2],
): Promise<T> {
  const reply = await call(method, url, options);
  expect(reply.status, `${method} ${url}: ${JSON.stringify(reply.json)}`).toBe(200);
  return reply.json as T;
}

/** A successful download. */
async function download(url: string): Promise<Reply> {
  const reply = await call('GET', url);
  expect(reply.status, `GET ${url}: ${JSON.stringify(reply.json)}`).toBe(200);
  expect(reply.headers.get('content-disposition')).toMatch(/^attachment; filename\*=UTF-8''/);
  return reply;
}

function upload(
  field: string,
  bytes: Buffer,
  name: string,
  fields: Record<string, string> = {},
): FormData {
  const form = new FormData();
  form.append(field, new Blob([new Uint8Array(bytes)]), name);
  for (const [key, value] of Object.entries(fields)) form.append(key, value);
  return form;
}

const example = (name: string): Buffer => readFileSync(path.join(EXAMPLES, name));

let model: FileRecord;
let lease: FileRecord;
let draft: DraftRecord;
let cr: ChangeRequestRecord;
let merged: VersionView;

describe('every route', () => {
  it('shows the app shell and compares two files without storing them', async () => {
    await ok('GET', '/bootstrap');
    const form = upload('a', example(MODEL), MODEL);
    form.append('b', new Blob([new Uint8Array(example(MODEL_EDITED))]), MODEL_EDITED);
    const compared = await ok<{ kind: string }>('POST', '/compare', { form });
    expect(compared.kind).toBe('xlsx');
  });

  it('adds files to a workspace and sets its rules', async () => {
    model = await ok('POST', `/workspaces/${workspaceId}/files`, {
      form: upload('file', example(MODEL), 'Harbor Way Model.xlsx', { message: 'As sent' }),
    });
    lease = await ok('POST', `/workspaces/${workspaceId}/files`, {
      form: upload('file', example(LEASE), 'Office Lease.docx'),
    });
    const rules = await ok<{ required_approvals: number }>(
      'PATCH',
      `/workspaces/${workspaceId}/settings`,
      {
        json: { requiredApprovals: 1, requireChecks: false, impactBps: null },
      },
    );
    expect(rules.required_approvals).toBe(1);
    await ok('GET', `/workspaces/${workspaceId}`);
    await ok('GET', `/files/${model.id}`);
  });

  it('follows a key output, and stops following it', async () => {
    const output = await ok<KeyOutputRecord>('POST', `/files/${model.id}/key-outputs`, {
      json: { sheet: 'Assumptions', r: 4, c: 2, label: 'Operating expenses' },
    });
    await ok('DELETE', `/key-outputs/${output.id}`);
  });

  it('drafts a change: in the browser, then by upload', async () => {
    draft = await ok('POST', `/files/${model.id}/drafts`, { json: { name: 'Lender comments' } });
    await ok<VersionView>('POST', `/drafts/${draft.id}/edits`, {
      json: { edits: [{ kind: 'set', sheet: 'Assumptions', addr: 'B5', input: '0.035' }] },
    });
    await ok<VersionView>('POST', `/drafts/${draft.id}/versions`, {
      form: upload('file', example(MODEL_EDITED), 'Harbor Way Model.xlsx', {
        message: 'From Excel',
      }),
    });
    await ok('GET', `/drafts/${draft.id}`);
    const edited = await download(`/drafts/${draft.id}/sample-edit?mistake=1`);
    expect(edited.headers.get('content-type')).toBe(XLSX);
  });

  it('reviews and merges a change request', async () => {
    cr = await ok('POST', `/drafts/${draft.id}/change-request`, {
      json: { title: 'Lender comments', description: 'Their markup', reviewers: ['vp'] },
    });
    await ok('PUT', `/change-requests/${cr.id}/reviewers`, { json: { reviewers: ['vp', 'pt'] } });
    const thread = await ok<CommentRecord>('POST', `/change-requests/${cr.id}/comments`, {
      json: { body: 'Is this the lender’s number?', anchor: { sheet: 'Assumptions', r: 5, c: 2 } },
    });
    expect(thread.anchor).toEqual({ sheet: 'Assumptions', r: 5, c: 2 });
    await ok('POST', `/change-requests/${cr.id}/comments`, {
      json: { body: 'Yes', parentId: thread.id },
      user: 'vp',
    });
    await ok('POST', `/comments/${thread.id}/resolve`, { json: {} });
    await ok('POST', `/change-requests/${cr.id}/rerun-checks`);
    await ok('GET', `/change-requests/${cr.id}`);
    await ok('GET', `/change-requests/${cr.id}/diff`);
    const evidence = await download(`/change-requests/${cr.id}/evidence?download=1`);
    expect(JSON.parse(evidence.bytes.toString())).toMatchObject({
      changeRequest: { number: cr.number },
    });
    await ok('POST', `/change-requests/${cr.id}/reviews`, {
      json: { state: 'approved' },
      user: 'vp',
    });
    await ok('POST', `/change-requests/${cr.id}/merge-preview`, { json: {} });
    merged = await ok('POST', `/change-requests/${cr.id}/merge`, { json: {}, user: 'vp' });
    expect(merged.draft_id).toBeNull();
    await ok('GET', `/change-requests/${cr.id}/evidence`);
  });

  it('looks back through the history of Main', async () => {
    const first = model.main_version_id;
    await ok('GET', `/versions/${merged.id}/view`);
    await ok('GET', `/versions/${first}/compare/${merged.id}`);
    await ok('POST', `/versions/${first}/tag`, { json: { tag: 'As sent' } });
    const locked = await ok<VersionView>('POST', `/versions/${first}/lock`, {
      json: { name: 'Sent to lender' },
    });
    expect(locked.locked).toBe(true);
    await ok('GET', `/files/${model.id}/since/${first}`);
    await ok('GET', `/files/${model.id}/blame?sheet=Assumptions&r=5&c=2`);
  });

  it('places a returned copy and drafts from it', async () => {
    const copy = await download(`/versions/${merged.id}/download`);
    const returned = await applyEdits(copy.bytes, [
      { kind: 'set', sheet: 'Assumptions', addr: 'B5', input: '0.04' },
    ]);
    const placed = await ok<PlacedCopy>('POST', `/files/${model.id}/place`, {
      form: upload('file', returned, 'Harbor Way Model (v2).xlsx'),
    });
    expect(placed).toMatchObject({ how: 'stamp', version: { id: merged.id } });
    await ok('POST', `/files/${model.id}/place/draft`, {
      json: {
        token: placed.token,
        versionId: placed.version.id,
        originalName: 'Harbor Way Model (v2).xlsx',
      },
    });
    await download(`/versions/${merged.id}/download?raw=1`);
  });

  it('edits a document, sends its redline, and closes and reopens its change request', async () => {
    const docDraft = await ok<DraftRecord>('POST', `/files/${lease.id}/drafts`, { json: {} });
    await ok('POST', `/drafts/${docDraft.id}/doc-edits`, {
      json: { blocks: [{ index: 1, text: 'A new second paragraph.' }] },
    });
    const docCr = await ok<ChangeRequestRecord>('POST', `/drafts/${docDraft.id}/change-request`, {
      json: { title: 'Tenant wording' },
    });
    await download(`/change-requests/${docCr.id}/redline`);
    await ok('POST', `/change-requests/${docCr.id}/close`);
    await ok('POST', `/change-requests/${docCr.id}/reopen`);
    await ok('POST', `/change-requests/${docCr.id}/close`);
    await ok('POST', `/drafts/${docDraft.id}/close`);
  });

  it('lists and hands out the sample files', async () => {
    const names = await ok<string[]>('GET', '/demo-files');
    expect(names).toContain(MODEL);
    await download(`/demo-files/${encodeURIComponent(MODEL)}`);
    expect((await call('GET', '/demo-files/..%2Fpackage.json')).status).toBe(404);
  });

  it('reached every route of the API', () => {
    const all = apiRoutes(services.wf, services.log, EXAMPLES).map(
      (r) => `${r.endpoint.method} ${r.endpoint.path}`,
    );
    const reached = new Set([...server.reached].map((e) => `${e.method} ${e.path}`));
    expect(all.filter((route) => !reached.has(route))).toEqual([]);
  });
});
