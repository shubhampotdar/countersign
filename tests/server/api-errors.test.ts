/**
 * Every failure under /api is answered with the contract's error shape
 * (`{ error, code, requestId }` and the fields that apply), with the status
 * its code stands for, and never with server internals.
 */
import { afterAll, beforeAll, describe, expect, it } from 'vitest';
import { ErrorBody } from '../../src/shared/api/common';
import { makeXlsx, type Spec } from '../helpers';
import {
  addPeople,
  openTestServices,
  startTestServer,
  type TestServer,
  type TestServices,
  PATIENT_TEST_MS,
} from './harness';

let services: TestServices;
let server: TestServer;

const RENT = (rent: number): Spec => ({ Model: [['Rent', rent]] });

beforeAll(async () => {
  // the demo, so each request acts as its first sample person without signing in
  services = openTestServices({ demo: true });
  addPeople(services, [['ana', 'Ana', 'Analyst']]);
  // workspace 1 and change request 1 are Ana's, so each refusal below is about the request, not access
  const { wf } = services;
  const workspace = wf.createWorkspace('Deals', '', { members: { ana: 'owner' } });
  const file = await wf.addFile(workspace.id, 'Model.xlsx', await makeXlsx(RENT(100)), 'ana');
  const draft = wf.startDraft(file.id, 'Rent', 'ana');
  const edited = await makeXlsx(RENT(110));
  await wf.addDraftVersion(draft.id, edited, 'Rent', 'ana', 'upload', 'Model.xlsx');
  await wf.openChangeRequest(draft.id, 'Rent', '', [], 'ana');
  server = await startTestServer(services);
}, PATIENT_TEST_MS);

afterAll(async () => {
  await server.close();
  services.close();
}, PATIENT_TEST_MS);

async function call(
  method: string,
  url: string,
  body?: string,
  headers: Record<string, string> = {},
): Promise<{ status: number; json: ErrorBody; requestId: string | null }> {
  const res = await fetch(server.api + url, {
    method,
    headers: { 'content-type': 'application/json', ...headers },
    body,
  });
  expect(res.headers.get('content-type')).toMatch(/application\/json/);
  const json = ErrorBody.parse(await res.json());
  return { status: res.status, json, requestId: res.headers.get('x-request-id') };
}

describe('API errors', () => {
  it('answers a missing record with 404 and the request id it sent in the header', async () => {
    const { status, json, requestId } = await call('GET', '/change-requests/41');
    expect(status).toBe(404);
    expect(json).toEqual({ error: 'Change request not found', code: 'not_found', requestId });
    expect(requestId).toMatch(/^[a-f0-9]{16}$/);
  });

  it('keeps a request id passed on by a proxy, and replaces one that is not safe to log', async () => {
    const kept = await call('GET', '/change-requests/41', undefined, {
      'x-request-id': 'edge-7.a_b',
    });
    expect(kept.requestId).toBe('edge-7.a_b');
    expect(kept.json.requestId).toBe('edge-7.a_b');
    const replaced = await call('GET', '/change-requests/41', undefined, {
      'x-request-id': 'two words',
    });
    expect(replaced.requestId).toMatch(/^[a-f0-9]{16}$/);
  });

  it('answers a malformed id with 400 naming the parameter, before touching the database', async () => {
    const { status, json } = await call('GET', '/files/abc');
    expect(status).toBe(400);
    expect(json).toMatchObject({
      code: 'invalid_request',
      error: 'id must be a positive whole number.',
      fields: [{ path: 'id', message: 'must be a positive whole number' }],
    });
  });

  it('answers malformed JSON with 400 and no parser details', async () => {
    const { status, json } = await call('POST', '/change-requests/1/comments', '{not json');
    expect(status).toBe(400);
    expect(json).toMatchObject({
      code: 'invalid_request',
      error: 'The request body is not valid JSON.',
    });
  });

  it('answers a body of the wrong shape with 400 naming each field', async () => {
    const { status, json } = await call(
      'PUT',
      '/change-requests/1/reviewers',
      JSON.stringify({ reviewers: 'ana', shownReviewers: [] }),
    );
    expect(status).toBe(400);
    expect(json).toMatchObject({
      code: 'invalid_request',
      error: 'reviewers must be a list.',
      fields: [{ path: 'reviewers', message: 'must be a list' }],
    });
  });

  it('says a required field is missing rather than of the wrong type', async () => {
    const { json } = await call('PUT', '/change-requests/1/reviewers', '{"shownReviewers":[]}');
    expect(json.fields).toEqual([{ path: 'reviewers', message: 'is required' }]);
  });

  it('answers an upload without its file with 400 naming the field', async () => {
    const res = await fetch(`${server.api}/workspaces/1/files`, {
      method: 'POST',
      body: new FormData(),
    });
    expect(res.status).toBe(400);
    expect(ErrorBody.parse(await res.json())).toMatchObject({
      code: 'invalid_request',
      fields: [{ path: 'file', message: 'is required' }],
    });
  });

  it('answers an upload over the size limit with 413', async () => {
    const form = new FormData();
    form.append('file', new Blob([Buffer.alloc(6 * 1024 * 1024)]), 'Big.xlsx');
    const res = await fetch(`${server.api}/workspaces/1/files`, { method: 'POST', body: form });
    expect(res.status).toBe(413);
    expect(ErrorBody.parse(await res.json())).toMatchObject({
      code: 'too_large',
      error: 'The file is larger than 5 MB.',
    });
  });

  it('answers an unknown API path with 404 rather than the web app', async () => {
    const { status, json } = await call('GET', '/no-such-thing');
    expect(status).toBe(404);
    expect(json).toMatchObject({ code: 'not_found', error: 'No API route for GET /no-such-thing' });
  });

  it('logs one line per request with its route pattern, never its URL', async () => {
    await call('GET', '/change-requests/41');
    const line = services.lines.filter((l) => l.message === 'Request').at(-1);
    expect(line).toMatchObject({
      level: 'info',
      method: 'GET',
      route: 'GET /api/change-requests/:id',
      status: 404,
    });
    // who asked is settled before the route runs, so even a failure says who it was
    expect(line).toMatchObject({ userId: 'ana' });
    expect(typeof line?.durationMs).toBe('number');
    expect(JSON.stringify(line)).not.toContain('/change-requests/41');
  });
});

async function raw(
  method: string,
  url: string,
  body: BodyInit | undefined,
  headers: Record<string, string>,
): Promise<{ status: number; json: ErrorBody }> {
  const res = await fetch(server.api + url, { method, headers, body });
  return { status: res.status, json: ErrorBody.parse(await res.json()) };
}

describe('client mistakes', () => {
  it('answer a malformed percent-encoding in the address with 400', async () => {
    const { status, json } = await raw('GET', '/files/%E0%A4%A', undefined, {});
    expect(status).toBe(400);
    expect(json.code).toBe('invalid_request');
  });

  it('answer a body that says it is gzip but is not with 400', async () => {
    const { status, json } = await raw('PUT', '/change-requests/1/reviewers', '{"reviewers":[]}', {
      'content-type': 'application/json',
      'content-encoding': 'gzip',
    });
    expect(status).toBe(400);
    expect(json).toMatchObject({
      code: 'invalid_request',
      error: 'The request could not be read.',
    });
  });

  it('answer an upload with no boundary, or cut short, with 400', async () => {
    const noBoundary = await raw('POST', '/workspaces/1/files', 'x', {
      'content-type': 'multipart/form-data',
    });
    expect(noBoundary.status).toBe(400);
    expect(noBoundary.json.error).toBe('The upload could not be read.');
    const cut = await raw(
      'POST',
      '/workspaces/1/files',
      '--b\r\nContent-Disposition: form-data; name="file"; filename="a.xlsx"\r\n\r\nPK',
      { 'content-type': 'multipart/form-data; boundary=b' },
    );
    expect(cut.status).toBe(400);
    expect(cut.json.error).toBe('The upload could not be read.');
  });

  it('log the route of a request refused before its handler', async () => {
    await call('PUT', '/change-requests/1/reviewers', '{"reviewers":');
    expect(services.lines.filter((l) => l.message === 'Request').at(-1)).toMatchObject({
      route: 'PUT /api/change-requests/:id/reviewers',
      status: 400,
    });
    const form = new FormData();
    form.append('file', new Blob([Buffer.alloc(6 * 1024 * 1024)]), 'Big.xlsx');
    await fetch(`${server.api}/workspaces/1/files`, { method: 'POST', body: form });
    expect(services.lines.filter((l) => l.message === 'Request').at(-1)).toMatchObject({
      route: 'POST /api/workspaces/:id/files',
      status: 413,
    });
  });
});
