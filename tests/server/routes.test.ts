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
import type { ChangeRequestPageData, CommentRecord } from '../../src/shared/api/change-requests';
import type { Bootstrap, WorkspacePageData } from '../../src/shared/api/workspaces';
import type {
  FileHistoryVersion,
  FilePageData,
  KeyOutputRecord,
  PlacedCopy,
} from '../../src/shared/api/files';
import { apiRoutes } from '../../src/server/api';
import { createPasswordReset } from '../../src/server/auth/accounts';
import type { Me } from '../../src/shared/api/identity';
import type { InvitationCreated } from '../../src/shared/api/invitations';
import type { Session } from '../../src/shared/api/sessions';
import type { TokenCreated } from '../../src/shared/api/tokens';
import type { AdminUser, AdminWorkspace, AuditEvent } from '../../src/shared/api/admin';
import { ErrorBody, type Page } from '../../src/shared/api/common';
import type { Member } from '../../src/shared/api/members';
import {
  addPeople,
  ApiClient,
  type CallOptions,
  openTestServices,
  type Reply,
  startTestServer,
  type TestServer,
  type TestServices,
  shown,
  PATIENT_TEST_MS,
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
  workspaceId = services.wf.createWorkspace('Deals', 'Models and leases', {
    members: { ana: 'owner', vp: 'owner', pt: 'owner' },
  }).id;
  server = await startTestServer(services, { examplesDir: EXAMPLES });
  for (const id of ['ana', 'vp', 'pt']) people[id] = await new ApiClient(server).demoSignIn(id);
}, PATIENT_TEST_MS);

afterAll(async () => {
  await server.close();
  services.close();
}, PATIENT_TEST_MS);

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
    expect(await ok('GET', '/openapi.json')).toMatchObject({ openapi: '3.1.0' });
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
        json: {
          ...shown.settings(services, workspaceId),
          requiredApprovals: 1,
          requireChecks: false,
          impactBps: null,
        },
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
    const edited1 = await ok<VersionView>('POST', `/drafts/${draft.id}/edits`, {
      json: {
        edits: [{ kind: 'set', sheet: 'Assumptions', addr: 'B5', input: '0.035' }],
        headVersionId: draft.headVersionId,
      },
    });
    await ok<VersionView>('POST', `/drafts/${draft.id}/versions`, {
      form: upload('file', example(MODEL_EDITED), 'Harbor Way Model.xlsx', {
        message: 'From Excel',
        headVersionId: String(edited1.id),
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
    await ok('PUT', `/change-requests/${cr.id}/reviewers`, {
      json: { ...shown.reviewers(services, cr.id), reviewers: ['vp', 'pt'] },
    });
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
    const page = await ok<{ draft: { headVersionId: number } }>('GET', `/change-requests/${cr.id}`);
    await ok('POST', `/change-requests/${cr.id}/reviews`, {
      json: { state: 'approved', versionId: page.draft.headVersionId },
      user: 'vp',
    });
    // a check another system reports, and the reviewer told by notification
    const reported = await ok<{ status: string }>('POST', `/change-requests/${cr.id}/checks`, {
      json: { name: 'Lender model review', status: 'passed', summary: 'Matches the term sheet' },
    });
    expect(reported.status).toBe('passed');
    const inbox = await ok<Page<{ id: number; type: string }>>('GET', '/me/notifications', {
      user: 'vp',
    });
    expect(inbox.items.map((n) => n.type)).toContain('review_requested');
    expect(await ok('GET', '/me/notifications/unread-count', { user: 'vp' })).toMatchObject({
      unread: inbox.items.length,
    });
    await ok('PATCH', `/me/notifications/${inbox.items[0].id}`, {
      json: { read: true },
      user: 'vp',
    });
    await ok('POST', '/me/notifications/read-all', { user: 'vp' });
    await ok('GET', '/me/notification-preferences', { user: 'vp' });
    expect(
      await ok('PATCH', '/me/notification-preferences', {
        json: { email: { comment: false } },
        user: 'vp',
      }),
    ).toMatchObject({ email: { comment: false, mention: true }, emailAvailable: false });
    const preview = (await ok('POST', `/change-requests/${cr.id}/merge-preview`, { json: {} })) as {
      mainVersionId: number;
      draftVersionId: number;
    };
    await ok('POST', `/change-requests/${cr.id}/merged-diff`, { json: { against: 'draft' } });
    merged = await ok('POST', `/change-requests/${cr.id}/merge`, {
      json: { mainVersionId: preview.mainVersionId, draftVersionId: preview.draftVersionId },
      user: 'vp',
    });
    expect(merged.draftId).toBeNull();
    await ok('GET', `/change-requests/${cr.id}/evidence`);
    // one conflict whole: this merge decided none, so there is none to give
    const none = await call('GET', `/change-requests/${cr.id}/conflicts/none`);
    expect(none.status, JSON.stringify(none.json)).toBe(404);
    // a list of the pack, a page at a time
    const items = await ok<{ section: string; count: number; entries: unknown[] }>(
      'GET',
      `/change-requests/${cr.id}/evidence/list?section=whatChanged.items`,
    );
    expect(items).toMatchObject({ section: 'whatChanged.items', from: 0 });
    expect(items.entries).toHaveLength(items.count);
  });

  it('finds change requests and people, and sets a file’s default reviewers', async () => {
    const found = await ok<Page<{ id: number; workspace: { id: number } }>>(
      'GET',
      '/change-requests?q=lender&status=merged',
    );
    expect(found.items.map((c) => [c.id, c.workspace.id])).toEqual([[cr.id, workspaceId]]);
    const named = await ok<Page<{ id: string }>>('GET', '/people?q=ve');
    expect(named.items.map((p) => p.id)).toEqual(['vp']);
    expect(
      await ok('PUT', `/files/${model.id}/default-reviewers`, {
        json: { ...shown.defaultReviewers(services, model.id), reviewers: ['pt'] },
      }),
    ).toEqual({ reviewers: ['pt'] });
  });

  it('matches a sheet’s rows by a column, and says so', async () => {
    const set = { json: { sheet: 'Model', column: 1 } };
    const keys = { rowKeys: [{ sheet: 'Model', column: 1 }] };
    expect(await ok('PUT', `/files/${model.id}/row-keys`, set)).toEqual(keys);
    expect(await ok('GET', `/files/${model.id}/row-keys`)).toEqual(keys);
    await ok('PUT', `/files/${model.id}/row-keys`, { json: { sheet: 'Model', column: null } });
  });

  it('looks back through the history of Main', async () => {
    const first = model.mainVersionId;
    await ok('GET', `/versions/${merged.id}`);
    await ok('GET', `/versions/${merged.id}/view`);
    await ok('GET', `/versions/${merged.id}/sheet-window?rows=20&cols=10`);
    await ok('GET', `/versions/${merged.id}/cell-text?sheet=Returns&row=1&col=1`);
    await ok('GET', `/versions/${first}/compare/${merged.id}`);
    await ok('GET', `/versions/${first}/trace/${merged.id}?side=new&sheet=Returns&r=1&c=1`);
    await ok('GET', `/versions/${first}/compare/${merged.id}/find?sheet=Returns&q=1`);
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
    const edited = await ok<{ id: number }>('POST', `/drafts/${docDraft.id}/doc-edits`, {
      json: {
        blocks: [{ index: 1, text: 'A new second paragraph.' }],
        headVersionId: docDraft.headVersionId,
      },
    });
    // edits made on the version before, put on the newest
    const later = {
      editedOn: docDraft.headVersionId,
      onto: edited.id,
      blocks: [{ index: 3, text: 'A later fourth paragraph.' }],
    };
    await ok('POST', `/drafts/${docDraft.id}/rebase-preview`, { json: later });
    // no conflict here to read whole: reached, and refused as such
    const none = await call('POST', `/drafts/${docDraft.id}/rebase-conflict`, {
      json: { ...later, conflictId: 'paragraph|3' },
    });
    expect(none.status).toBe(404);
    await ok('POST', `/drafts/${docDraft.id}/rebase`, { json: later });
    const docCr = await ok<ChangeRequestRecord>('POST', `/drafts/${docDraft.id}/change-request`, {
      json: { title: 'Tenant wording' },
    });
    await download(`/change-requests/${docCr.id}/redline`);
    await ok('POST', `/change-requests/${docCr.id}/close`);
    await ok('POST', `/change-requests/${docCr.id}/reopen`);
    await ok('POST', `/change-requests/${docCr.id}/close`);
    await ok('POST', `/drafts/${docDraft.id}/close`);
  });

  it('pages every list one item at a time, in the order of the page that embeds it', async () => {
    /** Every item of a list, a page of one at a time; ids in order. */
    async function walk(url: string): Promise<number[]> {
      const ids: number[] = [];
      let cursor: string | null = null;
      do {
        const query: string = cursor ? `?limit=1&cursor=${cursor}` : '?limit=1';
        const got: Page<{ id: number }> = await ok('GET', url + query);
        expect(got.items.length).toBeLessThanOrEqual(1);
        ids.push(...got.items.map((item) => item.id));
        cursor = got.nextCursor;
      } while (cursor);
      return ids;
    }
    const space = await ok<WorkspacePageData>('GET', `/workspaces/${workspaceId}`);
    expect(space.filesNextCursor).toBeNull();
    expect(await walk(`/workspaces/${workspaceId}/files`)).toEqual(ids(space.files));
    expect(await walk(`/workspaces/${workspaceId}/change-requests`)).toEqual(ids(space.requests));
    const boot = await ok<Bootstrap>('GET', '/bootstrap');
    expect(await walk('/workspaces')).toEqual(ids(boot.workspaces));
    const file = await ok<FilePageData>('GET', `/files/${model.id}`);
    expect(file.versions.length).toBeGreaterThan(1);
    expect(await walk(`/files/${model.id}/versions`)).toEqual(ids(file.versions));
    expect(await walk(`/files/${model.id}/drafts`)).toEqual(ids(file.drafts));
    // each version on a page of one still says what it changed
    const second: Page<FileHistoryVersion> = await ok(
      'GET',
      `/files/${model.id}/versions?limit=1&cursor=${file.versions[0].number}`,
    );
    expect(second.items[0].changes).toEqual(file.versions[1].changes);
    // what the page counts is the whole list, not what it embeds
    expect(space.totals.files).toBe(space.files.length);
    expect(file.totals).toEqual({
      versions: file.versions.length,
      drafts: file.drafts.length,
      activeDrafts: file.drafts.filter((d) => d.status === 'active').length,
    });
    // a request's lists go back in time from the newest, which the page shows oldest first
    const page = await ok<ChangeRequestPageData>('GET', `/change-requests/${cr.id}`);
    const newestFirst = (items: Array<{ id: number }>) => ids(items).toReversed();
    expect(await walk(`/change-requests/${cr.id}/timeline`)).toEqual(newestFirst(page.timeline));
    expect(page.totals.timeline).toBe(page.timeline.length);
    expect(page.threads.length).toBeGreaterThan(0);
    expect(await walk(`/change-requests/${cr.id}/threads`)).toEqual(newestFirst(page.threads));
    expect(page.totals.threads).toBe(page.threads.length);
    const thread = page.threads[0];
    expect(await walk(`/comments/${thread.id}/replies`)).toEqual(ids(thread.replies));
    expect(await walk(`/drafts/${page.draft.id}/versions`)).toEqual(newestFirst(page.versions));
    expect(page.totals.versions).toBe(page.versions.length);
    const refused = await call('GET', `/workspaces/${workspaceId}/files?cursor=not-ours`);
    expect(refused.status).toBe(400);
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

/** The ids of a list, in order. */
const ids = (items: Array<{ id: number }>): number[] => items.map((item) => item.id);

const key = (e: { method: string; path: string }): string => `${e.method} ${e.path}`;

describe('every route of identity', () => {
  let accounts: TestServices;
  let site: TestServer;
  let admin: ApiClient;

  beforeAll(async () => {
    accounts = openTestServices();
    site = await startTestServer(accounts);
    admin = new ApiClient(site);
  }, PATIENT_TEST_MS);

  afterAll(async () => {
    await site.close();
    accounts.close();
  }, PATIENT_TEST_MS);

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
    expect(await okAs(admin, 'GET', '/idempotency/a-key-never-sent-here')).toEqual({
      state: 'none',
    });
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
    const workspace = accounts.wf.createWorkspace('Deals', '', {
      owner: accounts.db.users.byEmail('ada@example.com')?.id,
    });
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
    // every 409 says which conflict it is, in the contract's shape
    const refused = await stranger.call('POST', '/auth/password-reset', {
      json: { email: 'ben@example.com' },
    });
    expect(refused.status).toBe(409);
    expect(ErrorBody.parse(refused.json)).toMatchObject({ code: 'conflict', reason: 'other' });
    const ben = accounts.db.users.byEmail('ben@example.com');
    const { link } = createPasswordReset(accounts.identity, String(ben?.id), site.origin);
    const token = link.split('#')[1];
    expect(await okAs(stranger, 'POST', '/auth/password-reset/lookup', { token })).toMatchObject({
      email: 'ben@example.com',
    });
    await okAs(stranger, 'POST', '/auth/password-reset/complete', {
      token,
      password: 'a new password',
    });
  });

  it('administers people, settings and workspaces, whose members an owner manages', async () => {
    const users = await okAs<Page<AdminUser>>(admin, 'GET', '/admin/users');
    expect(users.items.map((u) => u.email)).toEqual(['ada@example.com', 'ben@example.com']);
    const made = await okAs<{ user: AdminUser; link: string }>(admin, 'POST', '/admin/users', {
      email: 'cy@example.com',
      name: 'Cy Reviewer',
    });
    expect(made.user).toMatchObject({ role: 'member', canSignIn: false, workspaces: 0 });
    expect(made.link).toMatch(new RegExp(`^${site.origin}/reset-password#[\\w-]{43}$`));
    const cy = made.user.id;
    expect(await okAs(admin, 'PATCH', `/admin/users/${cy}`, { role: 'admin' })).toMatchObject({
      role: 'admin',
    });
    expect(await okAs(admin, 'POST', `/admin/users/${cy}/end-access`)).toEqual({
      sessions: 0,
      tokens: 0,
    });
    const reset = await okAs<{ link: string }>(admin, 'POST', `/admin/users/${cy}/password-reset`);
    expect(reset.link).toContain('/reset-password#');

    expect(await okAs(admin, 'GET', '/admin/settings')).toEqual({ workspaceCreation: 'anyone' });
    await okAs(admin, 'PATCH', '/admin/settings', { workspaceCreation: 'admins' });
    expect(await okAs(admin, 'GET', '/instance')).toMatchObject({ workspaceCreation: 'admins' });
    await okAs(admin, 'PATCH', '/admin/settings', { workspaceCreation: 'anyone' });

    const ben = String(accounts.db.users.byEmail('ben@example.com')?.id);
    const bens = accounts.wf.createWorkspace('Ben’s deals', '', { owner: ben });
    const listed = await okAs<Page<AdminWorkspace>>(admin, 'GET', '/admin/workspaces');
    expect(listed.items.find((w) => w.id === bens.id)).toMatchObject({
      owners: [{ id: ben }],
      members: 1,
      yourRole: null,
    });
    expect((await admin.call('GET', `/workspaces/${bens.id}/members`)).status).toBe(404);
    expect(await okAs(admin, 'POST', `/admin/workspaces/${bens.id}/claim`)).toMatchObject({
      role: 'owner',
    });
    const members = await okAs<Page<Member>>(admin, 'GET', `/workspaces/${bens.id}/members`);
    expect(members.items.map((m) => [m.user.email, m.role])).toEqual([
      ['ada@example.com', 'owner'],
      ['ben@example.com', 'owner'],
    ]);
    await okAs(admin, 'PATCH', `/workspaces/${bens.id}/members/${ben}`, { role: 'viewer' });
    await okAs(admin, 'DELETE', `/workspaces/${bens.id}/members/${ben}`);

    const log = await okAs<Page<AuditEvent>>(admin, 'GET', '/admin/audit?limit=200');
    expect(log.items.map((e) => e.action)).toEqual(
      expect.arrayContaining(['workspace-claimed', 'member-role-changed', 'member-removed']),
    );
    const csv = await admin.call('GET', '/admin/audit/export?action=workspace-claimed');
    expect(csv.status).toBe(200);
    expect(csv.headers.get('content-type')).toMatch(/^text\/csv/);
    expect(csv.bytes.toString('utf8').split('\r\n')[1]).toContain('workspace-claimed');
  });

  it('makes a webhook, pings it, reads and resends its deliveries, and deletes it', async () => {
    const ada = String(accounts.db.users.byEmail('ada@example.com')?.id);
    const ws = accounts.wf.createWorkspace('Ada’s deals', '', { owner: ada });
    // the sender is not running here: deliveries wait in the queue
    accounts.webhooks.allowPrivate = true;
    const made = await okAs<{ webhook: { id: number }; secret: string }>(
      admin,
      'POST',
      `/workspaces/${ws.id}/webhooks`,
      { url: 'http://127.0.0.1:9/hook', events: ['change_request.opened'] },
    );
    expect(made.secret).toMatch(/^whsec_[\w-]{43}$/);
    const hook = made.webhook.id;
    const listed = await okAs<{ items: Array<{ id: number }> }>(
      admin,
      'GET',
      `/workspaces/${ws.id}/webhooks`,
    );
    expect(ids(listed.items)).toEqual([hook]);
    expect(
      await okAs(admin, 'PATCH', `/webhooks/${hook}`, {
        ...shown.webhook(accounts, hook),
        description: 'CI',
        active: false,
      }),
    ).toMatchObject({ description: 'CI', active: false });
    // a webhook that is off sends nothing, so it goes on again before the ping
    expect(
      await okAs(admin, 'PATCH', `/webhooks/${hook}`, {
        ...shown.webhook(accounts, hook),
        active: true,
      }),
    ).toMatchObject({
      active: true,
    });
    const pinged = await okAs<{ id: number; event: string }>(
      admin,
      'POST',
      `/webhooks/${hook}/ping`,
    );
    expect(pinged.event).toBe('ping');
    const deliveries = await okAs<Page<{ id: number }>>(
      admin,
      'GET',
      `/webhooks/${hook}/deliveries`,
    );
    expect(ids(deliveries.items)).toEqual([pinged.id]);
    const detail = await okAs<{ payload: string }>(
      admin,
      'GET',
      `/webhook-deliveries/${pinged.id}`,
    );
    expect(JSON.parse(detail.payload)).toMatchObject({ event: 'ping', deliveryId: pinged.id });
    const again = await okAs<{ redeliveryOf: number }>(
      admin,
      'POST',
      `/webhook-deliveries/${pinged.id}/redeliver`,
    );
    expect(again.redeliveryOf).toBe(pinged.id);
    const replaced = await okAs<{ secret: string }>(
      admin,
      'POST',
      `/webhooks/${hook}/secret`,
      shown.webhook(accounts, hook),
    );
    expect(replaced.secret).not.toBe(made.secret);
    await okAs(admin, 'DELETE', `/webhooks/${hook}`);
    accounts.webhooks.allowPrivate = false;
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
