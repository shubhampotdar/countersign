/**
 * What the API accepts: every number, string and array in a request has a
 * limit, every request body refuses keys it does not declare, and a comment
 * anchor names a cell or a paragraph that exists in a file of its kind. A
 * request outside these limits is a 400 that names the field, never a crash.
 */
import { readFileSync } from 'node:fs';
import path from 'node:path';
import { afterAll, beforeAll, describe, expect, it } from 'vitest';
import { ErrorBody } from '../../src/shared/api/common';
import { FIELDS_SHOWN } from '../../src/shared/api/bounds';
import { DECISIONS_MOST } from '../../src/shared/api/change-requests';
import { ColumnNumber, RowNumber } from '../../src/shared/api/engine';
import type { ChangeRequestRecord, DraftRecord, FileRecord } from '../../src/shared/api/records';
import {
  addPeople,
  ApiClient,
  openTestServices,
  type Reply,
  startTestServer,
  type TestServer,
  type TestServices,
  shown,
  PATIENT_TEST_MS,
} from './harness';
import { allEndpoints, fieldsOf, looseParts } from './schema-walk';

const EXAMPLES = path.resolve('examples');

let services: TestServices;
let server: TestServer;
let client: ApiClient;
let workspaceId = 0;
let bookDraft: DraftRecord;
let bookCr: ChangeRequestRecord;
let docDraft: DraftRecord;
let docCr: ChangeRequestRecord;

async function ok<T>(
  method: string,
  url: string,
  options: Parameters<ApiClient['call']>[2],
): Promise<T> {
  const reply = await client.call(method, url, options);
  expect(reply.status, `${method} ${url}: ${JSON.stringify(reply.json)}`).toBe(200);
  return reply.json as T;
}

function upload(name: string, as: string): FormData {
  const form = new FormData();
  form.append('file', new Blob([new Uint8Array(readFileSync(path.join(EXAMPLES, name)))]), as);
  return form;
}

function refusal(reply: Reply): ErrorBody {
  expect(reply.status, JSON.stringify(reply.json)).toBe(400);
  return ErrorBody.parse(reply.json);
}

beforeAll(async () => {
  services = openTestServices({ demo: true });
  addPeople(services, [['ana', 'Ana', 'Analyst']]);
  workspaceId = services.wf.createWorkspace('Deals', '', { members: { ana: 'owner' } }).id;
  server = await startTestServer(services);
  client = new ApiClient(server);
  const book = await ok<FileRecord>('POST', `/workspaces/${workspaceId}/files`, {
    form: upload('Harbor Way Model - as sent.xlsx', 'Model.xlsx'),
  });
  const doc = await ok<FileRecord>('POST', `/workspaces/${workspaceId}/files`, {
    form: upload('Office Lease - as sent to tenant.docx', 'Lease.docx'),
  });
  bookDraft = await ok('POST', `/files/${book.id}/drafts`, { json: {} });
  await ok('POST', `/drafts/${bookDraft.id}/edits`, {
    json: {
      edits: [{ kind: 'set', sheet: 'Assumptions', addr: 'B4', input: '1' }],
      headVersionId: head(bookDraft.id),
    },
  });
  bookCr = await ok('POST', `/drafts/${bookDraft.id}/change-request`, { json: { title: 'Model' } });
  docDraft = await ok<DraftRecord>('POST', `/files/${doc.id}/drafts`, { json: {} });
  await ok('POST', `/drafts/${docDraft.id}/doc-edits`, {
    json: {
      blocks: [{ index: 1, text: 'A new second paragraph.' }],
      headVersionId: head(docDraft.id),
    },
  });
  docCr = await ok('POST', `/drafts/${docDraft.id}/change-request`, { json: { title: 'Lease' } });
}, PATIENT_TEST_MS);

afterAll(async () => {
  await server.close();
  services.close();
}, PATIENT_TEST_MS);

/** The schema a field must have when its name says it is a row or a column; null for any other. */
function expected(key: string): unknown {
  if (/^(r|row)$/i.test(key)) return RowNumber;
  return /^(c|col|column)$/i.test(key) ? ColumnNumber : null;
}

describe('the contract', () => {
  it('limits every number, string and array a request may carry', () => {
    const loose = allEndpoints().flatMap((e) =>
      [
        ...(e.params ? looseParts(e.params, 'params', false) : []),
        ...(e.query ? looseParts(e.query, 'query', false) : []),
        ...(e.body ? looseParts(e.body, '', false) : []),
      ].map((part) => `${e.method} ${e.path} ${part}`),
    );
    expect(loose).toEqual([]);
  });

  it('types every field named like a row or a column as a row or a column', () => {
    const wrong = allEndpoints().flatMap((e) =>
      [
        ...(e.params ? fieldsOf(e.params, 'params') : []),
        ...(e.query ? fieldsOf(e.query, 'query') : []),
        ...(e.body ? fieldsOf(e.body, '') : []),
      ]
        .filter(([, key, schema]) => expected(key) !== null && schema !== expected(key))
        .map(([at]) => `${e.method} ${e.path} ${at}`),
    );
    expect(wrong).toEqual([]);
  });

  it('makes every request body refuse keys it does not declare', () => {
    const loose = allEndpoints().flatMap((e) =>
      (e.body ? looseParts(e.body, '', true) : [])
        .filter((part) => part.endsWith('accepts unknown keys'))
        .map((part) => `${e.method} ${e.path} ${part}`),
    );
    expect(loose).toEqual([]);
  });
});

/** The draft's newest version, which an edit names (409 when it has moved). */
const head = (draftId: number): number => services.wf.draft(draftId).headVersionId;

const edit = (change: Record<string, unknown>): Promise<Reply> =>
  client.call('POST', `/drafts/${bookDraft.id}/edits`, {
    json: { edits: [{ sheet: 'Assumptions', ...change }], headVersionId: head(bookDraft.id) },
  });

describe('workbook edits', () => {
  it('refuse a row past the last row of a sheet', async () => {
    const huge = refusal(await edit({ kind: 'deleteRow', row: 9007199254740991 }));
    expect(huge.fields).toEqual([
      { path: 'edits.0.row', message: 'must be a row from 1 to 1,048,576' },
    ]);
    refusal(await edit({ kind: 'insertRow', row: 1_048_577 }));
  });

  it('refuse an address that is not a cell of a sheet', async () => {
    for (const addr of ['A99999999999999999', 'XFE1', 'A0', 'b4', 'B4:C5', 'A1048577']) {
      const refused = refusal(await edit({ kind: 'set', addr, input: '1' }));
      expect(refused.fields, addr).toEqual([
        { path: 'edits.0.addr', message: 'must be a cell from A1 to XFD1048576, such as B4' },
      ]);
    }
  });
});

describe('the words of a refusal', () => {
  it('are the server’s own, never the schema library’s', async () => {
    const many = Array.from({ length: 10_001 }, () => ({
      kind: 'set',
      sheet: 'Assumptions',
      addr: 'B4',
      input: '1',
    }));
    expect(
      refusal(
        await client.call('POST', `/drafts/${bookDraft.id}/edits`, {
          json: { edits: many, headVersionId: head(bookDraft.id) },
        }),
      ).fields,
    ).toEqual([{ path: 'edits', message: 'must have at most 10,000 items' }]);
    const empty = await client.call('PUT', `/change-requests/${bookCr.id}/reviewers`, {
      json: { ...shown.reviewers(services, bookCr.id), reviewers: [''] },
    });
    expect(refusal(empty).fields).toEqual([{ path: 'reviewers.0', message: 'must not be empty' }]);
  });
});

const preview = (json: unknown): Promise<Reply> =>
  client.call('POST', `/change-requests/${bookCr.id}/merge-preview`, { json });
/** a refusal that stays small: the first FIELDS_SHOWN problems, each clipped, and the count */
function small(reply: Reply, count: number): ErrorBody {
  expect(reply.bytes.length).toBeLessThan(32 * 1024);
  const body = refusal(reply);
  expect(body.fields).toHaveLength(Math.min(FIELDS_SHOWN, count));
  expect(body.fieldCount).toBe(count);
  expect(body.error.length).toBeLessThan(1000);
  for (const field of body.fields ?? []) expect(field.path.length).toBeLessThanOrEqual(200);
  return body;
}

describe('a refusal of much that is wrong', () => {
  it('refuses more held decisions than a merge preview takes, all at once', async () => {
    const body = small(await preview({ held: Array.from({ length: 1_000_000 }, () => 1) }), 1);
    expect(body.fields).toEqual([
      {
        path: 'held',
        message: `must have at most ${DECISIONS_MOST.toLocaleString('en-US')} items`,
      },
    ]);
  });

  it('names the first of many wrong values, with how many there are', async () => {
    small(await preview({ held: Array.from({ length: DECISIONS_MOST }, () => 1) }), DECISIONS_MOST);
    const wrong = Object.fromEntries(Array.from({ length: 20_000 }, (_, i) => [`c${i}`, i]));
    small(await preview({ resolutions: wrong }), 20_000);
  });

  it('refuses more decisions than a merge has conflicts to decide, all at once, before reading them', async () => {
    const many = Object.fromEntries(
      Array.from({ length: DECISIONS_MOST + 1 }, (_, i) => [`c${i}`, i]),
    );
    const most = DECISIONS_MOST.toLocaleString('en-US');
    const sent = (DECISIONS_MOST + 1).toLocaleString('en-US');
    const words = [
      { path: 'resolutions', message: `must have at most ${most} entries (it has ${sent})` },
    ];
    expect(small(await preview({ resolutions: many }), 1).fields).toEqual(words);
    const merge = await client.call('POST', `/change-requests/${bookCr.id}/merge`, {
      json: { resolutions: many, mainVersionId: 1, draftVersionId: 1 },
    });
    expect(small(merge, 1).fields).toEqual(words);
  });

  it('names the first of many keys it does not take, with how many there are', async () => {
    const keys = Object.fromEntries(Array.from({ length: 20_000 }, (_, i) => [`extra${i}`, 1]));
    small(await preview(keys), 20_000);
  });

  it('clips a key it does not take', async () => {
    const body = small(await preview({ ['k'.repeat(4_000_000)]: 1 }), 1);
    expect(body.fields?.[0]?.path).toMatch(/^k+…$/);
  });
});

const blameOf = (query: string): Promise<Reply> =>
  client.call('GET', `/files/${bookDraft.fileId}/blame?sheet=Assumptions&${query}`);

describe('who last changed a cell', () => {
  it('is asked of a row and a column of a sheet, never past its edges', async () => {
    expect((await blameOf('r=4&c=2')).status).toBe(200);
    expect(refusal(await blameOf('r=99999999&c=2')).fields).toEqual([
      { path: 'r', message: 'must be a row from 1 to 1,048,576' },
    ]);
    expect(refusal(await blameOf('r=4&c=16385')).fields).toEqual([
      { path: 'c', message: 'must be a column from 1 to 16,384 (A to XFD)' },
    ]);
  });
});

describe('document edits', () => {
  it('refuse a paragraph past the end of the document', async () => {
    const reply = await client.call('POST', `/drafts/${docDraft.id}/doc-edits`, {
      json: { blocks: [{ index: 99_999, text: 'x' }], headVersionId: head(docDraft.id) },
    });
    expect(refusal(reply).code).toBe('invalid_request');
  });
});

describe('uploads', () => {
  it('keep a file name written in any script', async () => {
    const name = 'Modèle – été 模型.xlsx';
    const file = await ok<FileRecord>('POST', `/workspaces/${workspaceId}/files`, {
      form: upload('Harbor Way Model - as sent.xlsx', name),
    });
    expect(file.name).toBe(name);
  });
});

describe('request bodies', () => {
  it('refuse a key they do not declare, naming it', async () => {
    const reply = await client.call('PATCH', `/workspaces/${workspaceId}/settings`, {
      json: { ...shown.settings(services, workspaceId), dismissStale: false },
    });
    expect(refusal(reply).fields).toEqual([
      { path: 'dismissStale', message: 'is not a field of this request' },
    ]);
  });

  it('name each field as the record it changes does', async () => {
    const reply = await client.call('PATCH', `/workspaces/${workspaceId}/settings`, {
      json: { ...shown.settings(services, workspaceId), dismissStaleApprovals: false },
    });
    expect(reply.status).toBe(200);
    expect(services.db.workspaces.get(workspaceId)?.dismissStaleApprovals).toBe(false);
  });
});

const comment = (crId: number, anchor: unknown): Promise<Reply> =>
  client.call('POST', `/change-requests/${crId}/comments`, {
    json: { body: 'Look here', anchor },
  });

describe('comment anchors', () => {
  it('name a cell or a paragraph, and nothing else', async () => {
    for (const anchor of [
      {},
      { sheet: 'Assumptions' },
      { sheet: 'Assumptions', r: 4, c: 2, script: 'x' },
    ])
      refusal(await comment(bookCr.id, anchor));
  });

  it('must be of the file’s kind', async () => {
    refusal(await comment(bookCr.id, { block: 3, excerpt: 'Notices' }));
    refusal(await comment(docCr.id, { sheet: 'Assumptions', r: 4, c: 2, addr: 'B4' }));
  });

  it('must point at a sheet or a paragraph that exists', async () => {
    const sheet = refusal(
      await comment(bookCr.id, { sheet: 'No Such Sheet', r: 4, c: 2, addr: 'B4' }),
    );
    expect(sheet.error).toMatch(/No Such Sheet/);
    refusal(await comment(docCr.id, { block: 99_999 }));
  });

  it('are stored when they are right, and a comment without one is general', async () => {
    expect(
      (await comment(bookCr.id, { sheet: 'Assumptions', r: 4, c: 2, addr: 'B4' })).status,
    ).toBe(200);
    expect((await comment(docCr.id, { block: 3, excerpt: 'Notices must…' })).status).toBe(200);
    expect((await comment(docCr.id, null)).status).toBe(200);
  });
});
