/**
 * Working together (D18, D21): who is asked to review, who is told what, who
 * can be found, and what a person sees once they have left a workspace.
 */
import { afterAll, beforeAll, describe, expect, it } from 'vitest';
import { startBackground } from '../../src/server/background';
import { transportOptions } from '../../src/server/mail/sender';
import { ErrorBody, mention, type Page } from '../../src/shared/api/common';
import type { Notification } from '../../src/shared/api/notifications';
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
const as: Record<string, ApiClient> = {};
let workspaceId = 0;
let otherWorkspace = 0;
let fileId = 0;
let crId = 0;

/** Add a person with an account, and sign them in. */
async function person(id: string, name: string): Promise<void> {
  services.db.users.insertAccount({
    id,
    name,
    title: '',
    team: '',
    initials: name[0],
    color: '#000',
    email: `${id}@example.com`,
    role: 'member',
    passwordHash: await services.identity.passwords.hash('a long password'),
  });
  as[id] = new ApiClient(server);
  const reply = await as[id].call('POST', '/auth/sign-in', {
    json: { email: `${id}@example.com`, password: 'a long password' },
  });
  expect(reply.status).toBe(200);
}

async function ok<T>(who: string, method: string, url: string, json?: unknown): Promise<T> {
  const reply = await as[who].call(method, url, { json });
  expect(reply.status, `${who} ${method} ${url}: ${JSON.stringify(reply.json)}`).toBe(200);
  return reply.json as T;
}

/** The ids of the people `/people?query` offers `who`. */
const ids = async (who: string, query: string): Promise<string[]> =>
  (await ok<Page<{ id: string }>>(who, 'GET', `/people?${query}`)).items.map((p) => p.id);

const inbox = async (who: string): Promise<Notification[]> =>
  (await ok<Page<Notification>>(who, 'GET', '/me/notifications?limit=100')).items;

const types = async (who: string): Promise<string[]> =>
  (await inbox(who)).map((n) => n.type).toSorted();

beforeAll(async () => {
  services = openTestServices();
  server = await startTestServer(services);
  for (const [id, name] of [
    ['ana', 'Ana Owner'],
    ['bo', 'Bo Editor'],
    ['cy', 'Cy Reviewer'],
    ['dee', 'Dee Reviewer'],
    ['vi', 'Vi Viewer'],
    ['out', 'Otto Outsider'],
  ])
    await person(id, name);
  workspaceId = services.wf.createWorkspace('Deals', '', {
    members: { ana: 'owner', bo: 'editor', cy: 'reviewer', dee: 'reviewer', vi: 'viewer' },
  }).id;
  otherWorkspace = services.wf.createWorkspace('Elsewhere', '', { owner: 'out' }).id;
  fileId = (
    await services.wf.addFile(
      workspaceId,
      'Model.xlsx',
      await makeXlsx({ S: [['Rent', 1]] }),
      'ana',
    )
  ).id;
}, PATIENT_TEST_MS);

afterAll(async () => {
  await server.close();
  services.close();
}, PATIENT_TEST_MS);

describe('review rules (D21)', () => {
  it('lets an owner choose default reviewers, among members who may review', async () => {
    const outsider = await as.ana.call('PUT', `/files/${fileId}/default-reviewers`, {
      json: { ...shown.defaultReviewers(services, fileId), reviewers: ['dee', 'out'] },
    });
    expect(outsider.status).toBe(400);
    expect(ErrorBody.parse(outsider.json).fields?.[0].path).toBe('reviewers.1');
    const viewer = await as.ana.call('PUT', `/files/${fileId}/default-reviewers`, {
      json: { ...shown.defaultReviewers(services, fileId), reviewers: ['vi'] },
    });
    expect(viewer.status).toBe(400);
    expect(
      await ok('ana', 'PUT', `/files/${fileId}/default-reviewers`, {
        ...shown.defaultReviewers(services, fileId),
        reviewers: ['dee', 'dee'],
      }),
    ).toEqual({ reviewers: ['dee'] });
    expect(
      (await ok<{ defaultReviewers: string[] }>('ana', 'GET', `/files/${fileId}`)).defaultReviewers,
    ).toEqual(['dee']);
  });

  it('asks the default reviewers on every change request opened on the file', async () => {
    const draft = services.wf.startDraft(fileId, 'Rent', 'bo');
    await services.wf.addDraftVersion(
      draft.id,
      await makeXlsx({ S: [['Rent', 2]] }),
      'Rent up',
      'bo',
      'upload',
      'Model.xlsx',
    );
    crId = (await services.wf.openChangeRequest(draft.id, 'Rent goes up', '', ['cy'], 'bo')).id;
    expect(services.db.reviewers.of(crId).toSorted()).toEqual(['cy', 'dee']);
  });
});

describe('notifications (D18)', () => {
  it('tells each reviewer once, and only those newly asked when the list changes', async () => {
    expect(await types('cy')).toEqual(['review_requested']);
    expect(await types('dee')).toEqual(['review_requested']);
    await ok('bo', 'PUT', `/change-requests/${crId}/reviewers`, {
      ...shown.reviewers(services, crId),
      reviewers: ['cy', 'dee', 'ana'],
    });
    expect(await types('cy')).toEqual(['review_requested']);
    expect(await types('ana')).toEqual(['review_requested']);
    // nobody is told about what they did themselves
    expect(await types('bo')).toEqual([]);
  });

  it('tells someone mentioned, and the author of a comment, and counts what is unread', async () => {
    await ok('ana', 'POST', `/change-requests/${crId}/comments`, {
      body: `${mention('Cy Reviewer', 'cy')} can you check the rent?`,
    });
    expect(await types('cy')).toEqual(['mention', 'review_requested']);
    expect(await types('bo')).toEqual(['comment']);
    const [newest] = await inbox('cy');
    expect(newest).toMatchObject({
      type: 'mention',
      actor: { id: 'ana' },
      workspace: { id: workspaceId, name: 'Deals' },
      changeRequest: { id: crId, title: 'Rent goes up' },
      readAt: null,
    });
    expect(await ok('cy', 'GET', '/me/notifications/unread-count')).toEqual({ unread: 2 });
    expect(await ok('cy', 'PATCH', `/me/notifications/${newest.id}`, { read: true })).toMatchObject(
      { readAt: expect.any(String) },
    );
    const unread = await ok<Page<Notification>>('cy', 'GET', '/me/notifications?unread=true');
    expect(unread.items.map((n) => n.type)).toEqual(['review_requested']);
    // someone else's notification is not found
    expect(
      (await as.bo.call('PATCH', `/me/notifications/${newest.id}`, { json: { read: true } }))
        .status,
    ).toBe(404);
    expect(await ok('cy', 'POST', '/me/notifications/read-all')).toEqual({ updated: 1 });
    expect(await ok('cy', 'GET', '/me/notifications/unread-count')).toEqual({ unread: 0 });
  });

  it('keeps email choices, and says whether this instance sends email', async () => {
    const before = await ok<{ email: Record<string, boolean>; emailAvailable: boolean }>(
      'cy',
      'GET',
      '/me/notification-preferences',
    );
    expect(before.emailAvailable).toBe(false);
    const after = await ok<{ email: Record<string, boolean> }>(
      'cy',
      'PATCH',
      '/me/notification-preferences',
      { email: { mention: false } },
    );
    expect(after.email).toEqual({ ...before.email, mention: false });
  });

  it('never shows, counts or changes a notification from a workspace the person has left', async () => {
    const kept = await inbox('cy');
    expect(kept.length).toBeGreaterThan(0);
    await ok('ana', 'PATCH', `/me/notifications/${(await inbox('ana'))[0].id}`, { read: false });
    // cy and dee leave; dee was a default reviewer
    await ok('ana', 'DELETE', `/workspaces/${workspaceId}/members/cy`);
    await ok('ana', 'DELETE', `/workspaces/${workspaceId}/members/dee`);
    expect(await inbox('cy')).toEqual([]);
    expect(await ok('cy', 'GET', '/me/notifications/unread-count')).toEqual({ unread: 0 });
    expect(
      (await as.cy.call('PATCH', `/me/notifications/${kept[0].id}`, { json: { read: false } }))
        .status,
    ).toBe(404);
    expect(await ok('cy', 'POST', '/me/notifications/read-all')).toEqual({ updated: 0 });
    expect(services.db.defaultReviewers.of(fileId)).toEqual([]);
    // and nothing new reaches them from it
    await ok('ana', 'POST', `/change-requests/${crId}/comments`, {
      body: `${mention('Cy Reviewer', 'cy')} are you there?`,
    });
    // asked back, they see what they had, and nothing from while they were away
    services.db.members.put(workspaceId, 'cy', 'reviewer');
    expect((await inbox('cy')).map((n) => n.id)).toEqual(kept.map((n) => n.id));
    services.db.members.remove(workspaceId, 'cy');
  });
});

describe('finding people and change requests', () => {
  it('lists only people who share a workspace with you, by name', async () => {
    const people = await ok<Page<{ id: string }>>('bo', 'GET', '/people');
    expect(people.items.map((p) => p.id)).toEqual(['ana', 'bo', 'vi']);
    const named = await ok<Page<{ id: string }>>('bo', 'GET', '/people?q=view');
    expect(named.items.map((p) => p.id)).toEqual(['vi']);
    // a LIKE wildcard is a character, not a pattern
    expect((await ok<Page<unknown>>('bo', 'GET', '/people?q=%25')).items).toEqual([]);
    const paged = await ok<Page<{ id: string }>>('bo', 'GET', '/people?limit=2');
    expect(paged.items.map((p) => p.id)).toEqual(['ana', 'bo']);
    const rest = await ok<Page<{ id: string }>>(
      'bo',
      'GET',
      `/people?limit=2&cursor=${paged.nextCursor}`,
    );
    expect(rest).toEqual({ items: [expect.objectContaining({ id: 'vi' })], nextCursor: null });
    expect(
      (await ok<Page<{ id: string }>>('out', 'GET', '/people')).items.map((p) => p.id),
    ).toEqual(['out']);
  });

  it('offers a workspace’s current members, or those who may review, and no one else', async () => {
    // cy left Deals but still shares another workspace with bo
    const side = services.wf.createWorkspace('Side', '', {
      members: { bo: 'owner', cy: 'reviewer' },
    });
    expect(await ids('bo', `workspace=${workspaceId}`)).toEqual(['ana', 'bo', 'vi']);
    expect(await ids('bo', `workspace=${workspaceId}&can=review`)).toEqual(['ana', 'bo']);
    expect(await ids('bo', `workspace=${workspaceId}&can=review&q=ana`)).toEqual(['ana']);
    expect(await ids('bo', `workspace=${side.id}&can=review`)).toEqual(['bo', 'cy']);
    // to someone outside it, the workspace is not there, as on its own pages
    for (const query of [`workspace=${workspaceId}`, 'workspace=999999']) {
      const reply = await as.out.call('GET', `/people?${query}`);
      expect(reply.status, query).toBe(404);
      expect(ErrorBody.parse(reply.json).error).toBe('Workspace not found');
    }
    expect((await as.bo.call('GET', '/people?can=review')).status).toBe(400);
    services.db.members.remove(side.id, 'cy');
  });

  it('brings the people its rows name with every list, and with each later page', async () => {
    const cr = services.db.changeRequests.get(crId);
    const threads = await ok<Page<{ id: number }>>('bo', 'GET', `/change-requests/${crId}/threads`);
    const lists = [
      '/change-requests',
      `/workspaces/${workspaceId}/change-requests`,
      `/workspaces/${workspaceId}/change-requests?limit=1`,
      `/workspaces/${workspaceId}/files`,
      `/workspaces/${workspaceId}/invitations`,
      `/workspaces/${workspaceId}/webhooks`,
      `/files/${fileId}/versions`,
      `/files/${fileId}/drafts`,
      `/drafts/${cr?.draftId}/versions`,
      `/change-requests/${crId}/timeline`,
      `/change-requests/${crId}/threads`,
      `/comments/${threads.items[0].id}/replies`,
    ];
    const everyone = new Set(['ana', 'bo', 'cy', 'dee', 'vi', 'out']);
    for (const url of lists) {
      const { users, ...rest } = await ok<{ users?: Record<string, { name: string }> }>(
        'ana',
        'GET',
        url,
      );
      const named = [...JSON.stringify(rest).matchAll(/"([a-z]+)"/g)]
        .map((m) => m[1])
        .filter((id) => everyone.has(id));
      // those of them the workspace may name: members, and anyone who once acted in it
      const visible = services.db.users.ofWorkspaceAmong(workspaceId, named).map((u) => u.id);
      expect(Object.keys(users ?? {}).toSorted(), url).toEqual([...new Set(visible)].toSorted());
    }
    const found = await ok<{ users: Record<string, { name: string }> }>(
      'bo',
      'GET',
      '/change-requests',
    );
    expect(found.users.bo?.name).toBe('Bo Editor');
  });

  it('finds change requests across your workspaces, filtered', async () => {
    const find = async (who: string, query: string): Promise<number[]> =>
      (await ok<Page<{ id: number }>>(who, 'GET', `/change-requests?${query}`)).items.map(
        (c) => c.id,
      );
    expect(await find('bo', '')).toEqual([crId]);
    expect(await find('bo', 'q=RENT%20up')).toEqual([crId]);
    expect(await find('bo', 'q=rent%20down')).toEqual([]);
    expect(await find('bo', 'q=%25')).toEqual([]);
    expect(await find('bo', 'status=open&author=bo')).toEqual([crId]);
    expect(await find('bo', 'status=merged')).toEqual([]);
    expect(await find('bo', 'reviewer=ana')).toEqual([crId]);
    expect(await find('bo', `file=${fileId}&workspace=${workspaceId}`)).toEqual([crId]);
    expect(await find('bo', `workspace=${otherWorkspace}`)).toEqual([]);
    expect(await find('out', '')).toEqual([]);
    const inWorkspace = await ok<Page<{ id: number }>>(
      'ana',
      'GET',
      `/workspaces/${workspaceId}/change-requests?reviewer=ana&status=open`,
    );
    expect(inWorkspace.items.map((c) => c.id)).toEqual([crId]);
  });
});

describe('background work', () => {
  it('starts the webhook sender outside the demo and stops everything it started', () => {
    const idle = services.webhooks.wake;
    const stop = startBackground(
      services,
      {
        demo: false,
        email: null,
        webhooksAllowPrivate: false,
        baseUrl: undefined,
        host: '127.0.0.1',
        port: 0,
      },
      services.log,
    );
    expect(services.webhooks.wake).not.toBe(idle);
    stop();
    expect(services.webhooks.wake()).toBeUndefined();
  });

  it('sends email over TLS, or upgrades to it, except to a server on this machine', () => {
    expect(transportOptions('smtps://mail.example.com')).toMatchObject({
      secure: true,
      requireTLS: false,
    });
    expect(transportOptions('smtp://mail.example.com:587')).toMatchObject({
      secure: false,
      requireTLS: true,
    });
    expect(transportOptions('smtp://127.0.0.1:1025')).toMatchObject({ requireTLS: false });
    expect(transportOptions('smtp://localhost:1025')).toMatchObject({ requireTLS: false });
  });
});
