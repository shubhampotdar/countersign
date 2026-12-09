/**
 * Every route of the API, called over HTTP the way the web app calls it,
 * through one story: add a workbook and a document, draft, edit, open change
 * requests, comment, review, merge, look back through history, and use the
 * demo's sample files, as sample people of the demo; then, on an installation
 * with accounts, set up, sign in, manage sessions and tokens, invite, and
 * reset a password. The servers check every JSON response against its schema
 * in the contract (a mismatch fails the call with a 500 that names the
 * field), and the last test proves no route was left out.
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
import { createPasswordReset } from '../../src/server/auth/accounts';
import type { Me } from '../../src/shared/api/identity';
import type { InvitationCreated } from '../../src/shared/api/invitations';
import type { Session } from '../../src/shared/api/sessions';
import type { TokenCreated } from '../../src/shared/api/tokens';
import type { Page } from '../../src/shared/api/common';
import {
  addPeople,
  ApiClient,
  type CallOptions,
  openTestServices,
  type Reply,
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
/** a browser for each sample person */
const people: Record<string, ApiClient> = {};

beforeAll(async () => {
  services = openTestServices({ demo: true });
  addPeople(services, [
    ['ana', 'Ana', 'Analyst'],
    ['vp', 'Vera', 'Vice President'],
    ['pt', 'Pat', 'Partner'],
  ]);
  workspaceId = services.wf.createWorkspace('Deals', 'Models and leases').id;
  server = await startTestServer(services, { examplesDir: EXAMPLES });
  for (const id of ['ana', 'vp', 'pt']) people[id] = await new ApiClient(server).demoSignIn(id);
});

afterAll(async () => {
  await server.close();
  services.close();
});

/** Call the API as `user`, one of the sample people; a JSON body or form, and the reply. */
function call(
  method: string,
  url: string,
  options: CallOptions & { user?: string } = {},
): Promise<Reply> {
  return people[options.user ?? 'ana'].call(method, url, options);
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
    const rules = await ok<{ requiredApprovals: number }>(
      'PATCH',
      `/workspaces/${workspaceId}/settings`,
      {
        json: { requiredApprovals: 1, requireChecks: false, impactBps: null },
      },
    );
    expect(rules.requiredApprovals).toBe(1);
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
      changeRequest: { number: cr.number, workspaceId, fileId: model.id },
    });
    await ok('POST', `/change-requests/${cr.id}/reviews`, {
      json: { state: 'approved' },
      user: 'vp',
    });
    await ok('POST', `/change-requests/${cr.id}/merge-preview`, { json: {} });
    merged = await ok('POST', `/change-requests/${cr.id}/merge`, { json: {}, user: 'vp' });
    expect(merged.draftId).toBeNull();
    await ok('GET', `/change-requests/${cr.id}/evidence`);
  });

  it('looks back through the history of Main', async () => {
    const first = model.mainVersionId;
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
});

/** A successful call's JSON from `client`, on the installation with accounts. */
async function okAs<T>(client: ApiClient, method: string, url: string, json?: unknown): Promise<T> {
  const reply = await client.call(method, url, { json });
  expect(reply.status, `${method} ${url}: ${JSON.stringify(reply.json)}`).toBe(200);
  return reply.json as T;
}

const key = (e: { method: string; path: string }): string => `${e.method} ${e.path}`;

describe('every route of identity', () => {
  let accounts: TestServices;
  let site: TestServer;
  let admin: ApiClient;

  beforeAll(async () => {
    accounts = openTestServices();
    site = await startTestServer(accounts);
    admin = new ApiClient(site);
  });

  afterAll(async () => {
    await site.close();
    accounts.close();
  });

  it('sets up the first administrator, who then changes their profile and password', async () => {
    expect(await okAs(admin, 'GET', '/instance')).toMatchObject({
      setupRequired: true,
      demo: false,
    });
    const me = await okAs<Me>(admin, 'POST', '/auth/setup', {
      name: 'Ada Admin',
      email: 'Ada@Example.com',
      password: 'first password',
    });
    expect(me).toMatchObject({ email: 'ada@example.com', role: 'admin', initials: 'AA' });
    expect(await okAs(admin, 'GET', '/me')).toEqual(me);
    await okAs(admin, 'PATCH', '/me', { title: 'Operations' });
    await okAs(admin, 'POST', '/me/password', {
      currentPassword: 'first password',
      newPassword: 'second password',
    });
    expect(await okAs(admin, 'POST', '/workspaces', { name: 'Fund II' })).toMatchObject({
      name: 'Fund II',
    });
  });

  it('lists and ends sessions, and signs out and in', async () => {
    const laptop = new ApiClient(site);
    await okAs(laptop, 'POST', '/auth/sign-in', {
      email: 'ada@example.com',
      password: 'second password',
    });
    const sessions = await okAs<Page<Session>>(admin, 'GET', '/me/sessions');
    expect(sessions.items.filter((s) => s.current)).toHaveLength(1);
    const other = sessions.items.find((s) => !s.current);
    await okAs(admin, 'DELETE', `/me/sessions/${other?.id}`);
    await okAs(laptop, 'POST', '/auth/sign-in', {
      email: 'ada@example.com',
      password: 'second password',
    });
    expect(await okAs(admin, 'POST', '/me/sessions/end-others')).toEqual({ ended: 1 });
    await okAs(laptop, 'POST', '/auth/sign-out');
  });

  it('makes, lists and revokes an API token', async () => {
    const created = await okAs<TokenCreated>(admin, 'POST', '/me/tokens', {
      name: 'Nightly export',
      scope: 'read',
      expiresAt: null,
    });
    expect(created.secret).toMatch(/^csk_\d+_[\w-]{43}$/);
    expect((await okAs<Page<unknown>>(admin, 'GET', '/me/tokens')).items).toHaveLength(1);
    await okAs(admin, 'DELETE', `/me/tokens/${created.token.id}`);
  });

  it('invites someone, who accepts and joins', async () => {
    const workspace = accounts.wf.createWorkspace('Deals', '');
    const first = await okAs<InvitationCreated>(
      admin,
      'POST',
      `/workspaces/${workspace.id}/invitations`,
      {
        email: 'wrong@example.com',
        role: 'viewer',
      },
    );
    await okAs(admin, 'DELETE', `/invitations/${first.invitation.id}`);
    const { link } = await okAs<InvitationCreated>(
      admin,
      'POST',
      `/workspaces/${workspace.id}/invitations`,
      {
        email: 'ben@example.com',
        role: 'editor',
      },
    );
    expect(
      (await okAs<Page<unknown>>(admin, 'GET', `/workspaces/${workspace.id}/invitations`)).items,
    ).toHaveLength(1);
    const token = String(link).split('#')[1];
    const ben = new ApiClient(site);
    expect(await okAs(ben, 'POST', '/invitations/lookup', { token })).toMatchObject({
      accountExists: false,
    });
    const accepted = await okAs<{ me: Me }>(ben, 'POST', '/invitations/accept', {
      token,
      name: 'Ben Okafor',
      password: 'bens password',
    });
    expect(accepted.me.email).toBe('ben@example.com');
    expect(accounts.db.members.get(workspace.id, accepted.me.id)?.role).toBe('editor');
  });

  it('resets a forgotten password with a link', async () => {
    const stranger = new ApiClient(site);
    expect(
      (await stranger.call('POST', '/auth/password-reset', { json: { email: 'ben@example.com' } }))
        .status,
    ).toBe(409);
    const ben = accounts.db.users.byEmail('ben@example.com');
    const link = createPasswordReset(accounts.identity, String(ben?.id), site.origin);
    const token = link.split('#')[1];
    expect(await okAs(stranger, 'POST', '/auth/password-reset/lookup', { token })).toMatchObject({
      email: 'ben@example.com',
    });
    await okAs(stranger, 'POST', '/auth/password-reset/complete', {
      token,
      password: 'a new password',
    });
  });

  it('reached every route of the API, in the demo and outside it', () => {
    const routes = [services, accounts].flatMap((s) =>
      apiRoutes({ ...s, examplesDir: EXAMPLES, maxUploadBytes: 1, version: '0' }),
    );
    const reached = new Set([...server.reached, ...site.reached].map(key));
    expect(
      [...new Set(routes.map((r) => key(r.endpoint)))].filter((route) => !reached.has(route)),
    ).toEqual([]);
  });
});
