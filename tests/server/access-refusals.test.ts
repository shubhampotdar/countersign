/**
 * A page says what you may do, and why not the rest, from the same decision
 * the routes make: for every role, on your own and on someone else's draft and
 * change request, an act the page offers is refused exactly when `access`
 * leaves it out, and in the words `access.refusals` gives for it.
 */
import { afterAll, beforeAll, describe, expect, it } from 'vitest';
import type { WorkspaceAccess, WorkspaceAction } from '../../src/shared/api/members';
import { makeXlsx } from '../helpers';
import {
  ApiClient,
  openTestServices,
  startTestServer,
  type TestServer,
  type TestServices,
  shown,
  PATIENT_TEST_MS,
} from './harness';

let services: TestServices;
let server: TestServer;
let workspaceId = 0;
let fileId = 0;
const ROLES = ['owner', 'editor', 'reviewer', 'viewer'] as const;
const clients = new Map<string, ApiClient>();

beforeAll(async () => {
  services = openTestServices();
  server = await startTestServer(services);
  const hash = await services.identity.passwords.hash('a long password');
  // one person per role, and Olga, an editor, whose draft and request are someone else's
  for (const id of [...ROLES, 'olga']) {
    services.db.users.insertAccount({
      id,
      name: id,
      title: '',
      team: '',
      initials: id[0].toUpperCase(),
      color: '#000',
      email: `${id}@example.com`,
      role: 'member',
      passwordHash: hash,
    });
    const client = new ApiClient(server);
    await client.call('POST', '/auth/sign-in', {
      json: { email: `${id}@example.com`, password: 'a long password' },
    });
    clients.set(id, client);
  }
  workspaceId = services.wf.createWorkspace('Deals', '', {
    owner: 'owner',
    members: { editor: 'editor', reviewer: 'reviewer', viewer: 'viewer', olga: 'editor' },
  }).id;
  fileId = (
    await services.wf.addFile(workspaceId, 'Book.xlsx', await makeXlsx({ S: [[1]] }), 'owner')
  ).id;
}, PATIENT_TEST_MS);

afterAll(async () => {
  await server.close();
  services.close();
}, PATIENT_TEST_MS);

/** A draft with one change, and a change request open on it, written by `author`. */
async function draftAndRequest(author: string) {
  const { wf, db } = services;
  // a reviewer or a viewer has one only from when they were an editor
  const role = db.members.roleOf(workspaceId, author);
  db.members.put(workspaceId, author, role === 'owner' ? 'owner' : 'editor');
  const draft = wf.startDraft(fileId, `by ${author}`, author);
  await wf.editDraft(draft.id, [{ kind: 'set', sheet: 'S', addr: 'A1', input: '2' }], 'e', author);
  const cr = await wf.openChangeRequest(draft.id, `by ${author}`, '', [], author);
  if (role) db.members.put(workspaceId, author, role);
  return { draftId: draft.id, crId: cr.id };
}

/** What a page's `access` says of `action`, against what the route answered. */
function agrees(
  access: WorkspaceAccess,
  action: WorkspaceAction,
  reply: { status: number; json: unknown },
): void {
  const why = JSON.stringify(reply.json);
  if (access.actions.includes(action)) {
    expect(reply.status, `${action} allowed, but: ${why}`).not.toBe(403);
    expect(access.refusals[action]).toBeUndefined();
  } else {
    expect(reply.status, `${action} refused, but: ${why}`).toBe(403);
    expect((reply.json as { error: string }).error).toBe(access.refusals[action]);
  }
}

describe.each(ROLES)('as the %s', (role) => {
  it.each([
    ['their own', role],
    ['someone else’s', 'olga'],
  ])('on %s draft and change request', async (_whose, author) => {
    const me = clients.get(role) as ApiClient;
    const { draftId, crId } = await draftAndRequest(author);

    const draftPage = await me.call('GET', `/drafts/${draftId}`);
    expect(draftPage.status).toBe(200);
    const onDraft = (draftPage.json as { access: WorkspaceAccess }).access;
    expect(onDraft.role).toBe(role);
    const head = services.wf.draft(draftId).headVersionId;
    // the editor's save
    agrees(
      onDraft,
      'contribute',
      await me.call('POST', `/drafts/${draftId}/edits`, {
        json: {
          edits: [{ kind: 'set', sheet: 'S', addr: 'B1', input: '3' }],
          message: 'm',
          headVersionId: head,
        },
      }),
    );

    const crPage = await me.call('GET', `/change-requests/${crId}`);
    expect(crPage.status).toBe(200);
    const onRequest = (crPage.json as { access: WorkspaceAccess }).access;
    agrees(
      onRequest,
      'comment',
      await me.call('POST', `/change-requests/${crId}/comments`, { json: { body: 'a note' } }),
    );
    agrees(
      onRequest,
      'review',
      await me.call('POST', `/change-requests/${crId}/reviews`, {
        json: {
          state: 'changes_requested',
          body: 'one thing',
          versionId: services.wf.draft(draftId).headVersionId,
        },
      }),
    );
    agrees(
      onRequest,
      'contribute',
      await me.call('PUT', `/change-requests/${crId}/reviewers`, {
        json: { ...shown.reviewers(services, crId), reviewers: [] },
      }),
    );
    agrees(
      onRequest,
      'merge',
      await me.call('POST', `/change-requests/${crId}/merge-preview`, {
        json: { resolutions: {} },
      }),
    );
    agrees(
      onRequest,
      'merge',
      await me.call('POST', `/change-requests/${crId}/merged-diff`, { json: {} }),
    );
    agrees(onRequest, 'contribute', await me.call('POST', `/change-requests/${crId}/close`));
    // what an owner sets: the file's default reviewers, and the workspace's settings
    agrees(
      onRequest,
      'manage',
      await me.call('PUT', `/files/${fileId}/default-reviewers`, {
        json: {
          ...shown.defaultReviewers(services, fileId),
          reviewers: services.db.defaultReviewers.of(fileId),
        },
      }),
    );
    agrees(
      onRequest,
      'administer',
      await me.call('PATCH', `/workspaces/${workspaceId}/settings`, {
        json: {
          ...shown.settings(services, workspaceId),
          requireChecks: services.wf.workspace(workspaceId).requireChecks,
        },
      }),
    );

    // reopening, while another request is open on the draft: refused by role first, then by that
    const { wf, db } = services;
    if (wf.cr(crId).status === 'open') wf.closeChangeRequest(crId, author);
    const roleOfAuthor = db.members.roleOf(workspaceId, author);
    db.members.put(workspaceId, author, roleOfAuthor === 'owner' ? 'owner' : 'editor');
    await wf.openChangeRequest(draftId, 'another', '', [], author);
    if (roleOfAuthor) db.members.put(workspaceId, author, roleOfAuthor);
    const closed = (
      (await me.call('GET', `/change-requests/${crId}`)).json as { access: WorkspaceAccess }
    ).access;
    const reopen = await me.call('POST', `/change-requests/${crId}/reopen`);
    const why = JSON.stringify(reopen.json);
    if (closed.actions.includes('contribute')) {
      expect(reopen.status, why).toBe(409);
      expect((reopen.json as { error: string }).error).toBe(closed.refusals.reopen);
    } else {
      expect(reopen.status, why).toBe(403);
      expect((reopen.json as { error: string }).error).toBe(closed.refusals.contribute);
      expect(closed.refusals.reopen).toBeUndefined();
    }
  });
});

it('tells an editor on someone else’s draft why, in the words the save is refused with', async () => {
  const { draftId } = await draftAndRequest('olga');
  const page = await (clients.get('editor') as ApiClient).call('GET', `/drafts/${draftId}`);
  expect((page.json as { access: WorkspaceAccess }).access.refusals.contribute).toBe(
    'You are an editor in this workspace; only its owners can change someone else’s draft or change request.',
  );
});

it('shows an instance administrator who is not a member no workspace page at all, then an owner’s once they claim it', async () => {
  const { db } = services;
  db.users.insertAccount({
    id: 'admin',
    name: 'admin',
    title: '',
    team: '',
    initials: 'A',
    color: '#000',
    email: 'admin@example.com',
    role: 'admin',
    passwordHash: await services.identity.passwords.hash('a long password'),
  });
  const admin = new ApiClient(server);
  await admin.call('POST', '/auth/sign-in', {
    json: { email: 'admin@example.com', password: 'a long password' },
  });
  const { draftId, crId } = await draftAndRequest('olga');
  const pages = [
    `/workspaces/${workspaceId}`,
    `/files/${fileId}`,
    `/drafts/${draftId}`,
    `/change-requests/${crId}`,
  ];
  // not a member: as if none of it were there, and no access map, refusals or not
  for (const page of pages) {
    const reply = await admin.call('GET', page);
    expect(reply.status, page).toBe(404);
    expect(reply.json).not.toHaveProperty('access');
  }
  // made an owner by claiming it: an owner's map, refusing nothing an owner may do
  expect((await admin.call('POST', `/admin/workspaces/${workspaceId}/claim`)).status).toBe(200);
  for (const page of pages) {
    const reply = await admin.call('GET', page);
    expect(reply.status, page).toBe(200);
    const { access } = reply.json as { access: WorkspaceAccess };
    expect(access.role).toBe('owner');
    expect(access.refusals, page).toEqual({});
  }
  db.members.remove(workspaceId, 'admin');
});
