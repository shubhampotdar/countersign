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
});

afterAll(async () => {
  await server.close();
  services.close();
});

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
      await me.call('PUT', `/change-requests/${crId}/reviewers`, { json: { reviewers: [] } }),
    );
    agrees(
      onRequest,
      'merge',
      await me.call('POST', `/change-requests/${crId}/merge-preview`, {
        json: { resolutions: {} },
      }),
    );
    agrees(onRequest, 'contribute', await me.call('POST', `/change-requests/${crId}/close`));
  });
});

it('tells an editor on someone else’s draft why, in the words the save is refused with', async () => {
  const { draftId } = await draftAndRequest('olga');
  const page = await (clients.get('editor') as ApiClient).call('GET', `/drafts/${draftId}`);
  expect((page.json as { access: WorkspaceAccess }).access.refusals.contribute).toBe(
    'You are an editor in this workspace; only its owners can change someone else’s draft or change request.',
  );
});
