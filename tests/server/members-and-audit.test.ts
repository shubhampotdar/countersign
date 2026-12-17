/**
 * Membership as people meet it (D8): what each sees, the last owner, who may
 * create a workspace, an administrator claiming one. And the audit log (D16):
 * what it records, with whom and from where, that nothing changes it, and its
 * pages, filters and export.
 */
import { afterAll, beforeAll, describe, expect, it } from 'vitest';
import type { AuditEvent } from '../../src/shared/api/admin';
import type { ErrorBody, Page } from '../../src/shared/api/common';
import type { ChangeRequestPageData } from '../../src/shared/api/change-requests';
import type { DraftPageData } from '../../src/shared/api/drafts';
import type { InvitationCreated } from '../../src/shared/api/invitations';
import type { Member } from '../../src/shared/api/members';
import type { Bootstrap, WorkspacePageData } from '../../src/shared/api/workspaces';
import { csvField, setUserRole } from '../../src/server/auth/admin';
import { COMMAND_LINE } from '../../src/server/auth/audit';
import { makeXlsx } from '../helpers';
import {
  ApiClient,
  openTestServices,
  type Reply,
  startTestServer,
  type TestServer,
  type TestServices,
  shown,
  PATIENT_TEST_MS,
} from './harness';

const PASSWORD = 'a long password';
/** Each person, and their instance role. */
const PEOPLE = ['own', 'ed', 'rev', 'view', 'out', 'adm'] as const;
type Person = (typeof PEOPLE)[number];

let services: TestServices;
let server: TestServer;
const as = {} as Record<Person, ApiClient>;
let deals = 0;
let elsewhere = 0;
let crId = 0;
let ownersCr = 0;
let draftId = 0;

async function ok<T>(who: ApiClient, method: string, url: string, json?: unknown): Promise<T> {
  const reply = await who.call(method, url, { json });
  expect(reply.status, `${method} ${url}: ${JSON.stringify(reply.json)}`).toBe(200);
  return reply.json as T;
}

const error = (reply: Reply): string => (reply.json as ErrorBody).error;

async function log(query = ''): Promise<AuditEvent[]> {
  return (await ok<Page<AuditEvent>>(as.adm, 'GET', `/admin/audit?limit=200${query}`)).items;
}

beforeAll(async () => {
  services = openTestServices();
  const { db, wf, identity } = services;
  const hash = await identity.passwords.hash(PASSWORD);
  for (const id of PEOPLE)
    db.users.insertAccount({
      id,
      name: `Person ${id}`,
      title: '',
      team: '',
      initials: id[0],
      color: '#000',
      email: `${id}@example.com`,
      role: id === 'adm' ? 'admin' : 'member',
      passwordHash: hash,
    });
  elsewhere = wf.createWorkspace('Elsewhere', '', { owner: 'out' }).id;
  deals = wf.createWorkspace('Deals', '', {
    members: { own: 'owner', ed: 'editor', rev: 'reviewer', view: 'viewer' },
  }).id;
  const file = await wf.addFile(deals, 'Model.xlsx', await makeXlsx({ S: [['Rent', 1]] }), 'own');
  for (const [author, rent] of [
    ['ed', 2],
    ['own', 3],
  ] as const) {
    const draft = wf.startDraft(file.id, `${author}'s`, author);
    await wf.addDraftVersion(
      draft.id,
      await makeXlsx({ S: [['Rent', rent]] }),
      'Rent',
      author,
      'upload',
      'Model.xlsx',
    );
    const cr = await wf.openChangeRequest(draft.id, 'Rent', '', ['rev'], author);
    if (author === 'ed') [crId, draftId] = [cr.id, draft.id];
    else ownersCr = cr.id;
  }
  server = await startTestServer(services);
  for (const id of PEOPLE) {
    as[id] = new ApiClient(server);
    await ok(as[id], 'POST', '/auth/sign-in', { email: `${id}@example.com`, password: PASSWORD });
  }
}, PATIENT_TEST_MS);

afterAll(async () => {
  await server.close();
  services.close();
}, PATIENT_TEST_MS);

describe('membership', () => {
  it('shows each person only their workspaces, and only the people in them', async () => {
    const boot = await ok<Bootstrap>(as.view, 'GET', '/bootstrap');
    expect(boot.workspaces.map((w) => [w.name, w.role])).toEqual([['Deals', 'viewer']]);
    // you; the others come with the pages that name them (and members with GET /people)
    expect(boot.users.map((u) => u.id)).toEqual(['view']);
    const page = await ok<WorkspacePageData>(as.view, 'GET', `/workspaces/${deals}`);
    const named = Object.keys(page.users).toSorted();
    expect(named).toEqual(expect.arrayContaining(['ed', 'own']));
    expect(named).not.toContain('out');
    for (const id of named) expect(JSON.stringify({ ...page, users: {} })).toContain(`"${id}"`);
    const theirs = await ok<Bootstrap>(as.out, 'GET', '/bootstrap');
    expect(theirs.workspaces.map((w) => w.name)).toEqual(['Elsewhere']);
    expect(theirs.users.map((u) => u.id)).toEqual(['out']);
    // nor does an administrator see into a workspace they are not in
    expect((await ok<Bootstrap>(as.adm, 'GET', '/bootstrap')).workspaces).toEqual([]);
    expect((await as.adm.call('GET', `/workspaces/${deals}`)).status).toBe(404);
  });

  it('tells each page’s reader what they may do there', async () => {
    const page = await ok<WorkspacePageData>(as.view, 'GET', `/workspaces/${deals}`);
    expect(page.access).toMatchObject({ role: 'viewer', actions: ['read'] });
    // and why not the rest, in the words the refusal uses
    expect(Object.keys(page.access.refusals).toSorted()).toEqual([
      'administer',
      'comment',
      'contribute',
      'manage',
      'merge',
      'review',
    ]);
    expect(page.access.refusals.comment).toBe(
      'You are a viewer in this workspace; only owners, editors and reviewers can comment.',
    );
    const mine = await ok<ChangeRequestPageData>(as.ed, 'GET', `/change-requests/${crId}`);
    // nobody reviews their own change request
    expect(mine.access.actions).toEqual(['read', 'comment', 'contribute', 'merge']);
    expect(mine.access.refusals.review).toBe(
      'You cannot approve or request changes on your own change request.',
    );
    const theirs = await ok<ChangeRequestPageData>(as.ed, 'GET', `/change-requests/${ownersCr}`);
    expect(theirs.access.actions).toEqual(['read', 'comment', 'review', 'merge']);
    const draft = await ok<DraftPageData>(as.own, 'GET', `/drafts/${draftId}`);
    expect(draft.access).toEqual({
      role: 'owner',
      actions: ['read', 'comment', 'review', 'contribute', 'merge', 'manage', 'administer'],
      refusals: {},
    });
  });

  it('asks for reviews only from members who can review', async () => {
    const viewer = await as.ed.call('PUT', `/change-requests/${crId}/reviewers`, {
      json: { ...shown.reviewers(services, crId), reviewers: ['view'] },
    });
    expect(viewer.status).toBe(400);
    expect(error(viewer)).toBe(
      'Person view cannot review in this workspace: only its owners, editors and reviewers can.',
    );
    const outsider = await as.own.call('PATCH', `/workspaces/${deals}/settings`, {
      json: { ...shown.settings(services, deals), impactBps: 50, impactApprover: 'out' },
    });
    expect(outsider.status).toBe(400);
    await ok(as.ed, 'PUT', `/change-requests/${crId}/reviewers`, {
      ...shown.reviewers(services, crId),
      reviewers: ['rev'],
    });
  });

  it('keeps one owner: the last cannot leave or step down', async () => {
    const lastOwner =
      'Person own is the only owner of this workspace. Make someone else an owner first.';
    const demoted = await as.own.call('PATCH', `/workspaces/${deals}/members/own`, {
      json: { role: 'editor' },
    });
    expect([demoted.status, error(demoted)]).toEqual([409, lastOwner]);
    const removed = await as.own.call('DELETE', `/workspaces/${deals}/members/own`);
    expect([removed.status, error(removed)]).toEqual([409, lastOwner]);
    // with a second owner, either may step down, and then the other is the last
    await ok(as.own, 'PATCH', `/workspaces/${deals}/members/ed`, { role: 'owner' });
    await ok(as.ed, 'PATCH', `/workspaces/${deals}/members/own`, { role: 'editor' });
    expect((await as.ed.call('DELETE', `/workspaces/${deals}/members/ed`)).status).toBe(409);
    await ok(as.ed, 'PATCH', `/workspaces/${deals}/members/own`, { role: 'owner' });
    await ok(as.own, 'PATCH', `/workspaces/${deals}/members/ed`, { role: 'editor' });
    const members = await ok<Page<Member>>(as.view, 'GET', `/workspaces/${deals}/members`);
    expect(members.items.map((m) => [m.user.id, m.role])).toEqual([
      ['own', 'owner'],
      ['ed', 'editor'],
      ['rev', 'reviewer'],
      ['view', 'viewer'],
    ]);
  });

  it('keeps the higher role when an invitation is accepted by someone already in', async () => {
    const { link } = await ok<InvitationCreated>(
      as.own,
      'POST',
      `/workspaces/${deals}/invitations`,
      {
        email: 'out@example.com',
        role: 'viewer',
      },
    );
    // they join some other way before using the link
    services.db.members.put(deals, 'out', 'editor');
    const token = String(link).split('#')[1];
    await ok(as.out, 'POST', '/invitations/accept', { token });
    expect(services.db.members.roleOf(deals, 'out')).toBe('editor');
    services.db.members.remove(deals, 'out');
  });

  it('lets an administrator make themself an owner, and records it', async () => {
    const claim = await as.adm.call('POST', `/admin/workspaces/${elsewhere}/claim`, {
      headers: { 'x-request-id': 'claim-1' },
    });
    expect(claim.status).toBe(200);
    expect((await ok<Bootstrap>(as.adm, 'GET', '/bootstrap')).workspaces).toMatchObject([
      { name: 'Elsewhere', role: 'owner' },
    ]);
    const [event] = await log('&action=workspace-claimed');
    expect(event).toMatchObject({
      actor: { id: 'adm', name: 'Person adm' },
      target: { type: 'workspace', id: String(elsewhere), label: 'Elsewhere' },
      workspaceId: elsewhere,
      requestId: 'claim-1',
      detail: { roleBefore: null },
    });
    expect(event.address).toMatch(/127\.0\.0\.1/);
    expect((await as.own.call('POST', `/admin/workspaces/${elsewhere}/claim`)).status).toBe(403);
  });

  it('lets anyone signed in create a workspace, unless an administrator says only they may', async () => {
    await ok(as.view, 'POST', '/workspaces', { name: 'Mine' });
    await ok(as.adm, 'PATCH', '/admin/settings', { workspaceCreation: 'admins' });
    try {
      const refused = await as.view.call('POST', '/workspaces', { json: { name: 'Another' } });
      expect([refused.status, error(refused)]).toEqual([
        403,
        'Only an administrator can create a workspace on this instance.',
      ]);
      await ok(as.adm, 'POST', '/workspaces', { name: 'Theirs' });
    } finally {
      await ok(as.adm, 'PATCH', '/admin/settings', { workspaceCreation: 'anyone' });
    }
    const created = await log('&action=workspace-created');
    expect(created.map((e) => [e.actor?.id, e.target?.label])).toEqual([
      ['adm', 'Theirs'],
      ['view', 'Mine'],
    ]);
  });
});

describe('the audit log', () => {
  it('records sign-ins, and failed ones by the address tried', async () => {
    const stranger = new ApiClient(server);
    for (const email of ['rev@example.com', 'nobody@example.com'])
      await stranger.call('POST', '/auth/sign-in', { json: { email, password: 'wrong password' } });
    const failed = await log('&action=sign-in-failed');
    expect(failed.map((e) => [e.target?.label ?? null, e.detail.email])).toEqual([
      [null, 'nobody@example.com'],
      ['rev@example.com', 'rev@example.com'],
    ]);
    expect(failed.every((e) => e.actor === null)).toBe(true);
    expect((await log('&action=sign-in&actor=ed')).length).toBe(1);
  });

  it('records merges, locks, settings, tokens and invitations, with who and from where', async () => {
    await services.wf.review(
      crId,
      'approved',
      '',
      'rev',
      services.wf.draft(services.wf.cr(crId).draftId).headVersionId,
    );
    // the versions the merge page was shown
    const merged = await as.ed.call('POST', `/change-requests/${crId}/merge`, {
      json: {
        mainVersionId: services.wf.file(services.wf.cr(crId).fileId).mainVersionId,
        draftVersionId: services.wf.draft(services.wf.cr(crId).draftId).headVersionId,
      },
      headers: { 'x-request-id': 'merge-1' },
    });
    expect(merged.status, JSON.stringify(merged.json)).toBe(200);
    const version = (merged.json as { id: number }).id;
    await ok(as.own, 'POST', `/versions/${version}/lock`, { name: 'IC version' });
    await ok(as.own, 'PATCH', `/workspaces/${deals}/settings`, {
      ...shown.settings(services, deals),
      requiredApprovals: 2,
    });
    const { token } = await ok<{ token: { id: number } }>(as.rev, 'POST', '/me/tokens', {
      name: 'Nightly',
      scope: 'read',
      expiresAt: null,
    });
    await ok(as.rev, 'DELETE', `/me/tokens/${token.id}`);
    const events = await log(`&workspace=${deals}`);
    const [merge] = events.filter((e) => e.action === 'merged');
    expect(merge).toMatchObject({
      actor: { id: 'ed' },
      target: { type: 'change-request', id: String(crId) },
      requestId: 'merge-1',
      detail: { author: 'ed' },
    });
    expect(events.find((e) => e.action === 'version-locked')?.detail).toEqual({
      name: 'IC version',
    });
    expect(events.find((e) => e.action === 'workspace-settings-changed')?.detail).toEqual({
      requiredApprovals: 2,
    });
    expect((await log('&actor=rev')).map((e) => e.action).slice(0, 2)).toEqual([
      'token-revoked',
      'token-created',
    ]);
    expect(events.map((e) => e.action)).toEqual(
      expect.arrayContaining(['invitation-created', 'invitation-accepted']),
    );
  });

  it('records what the command line does, with no person and no address', async () => {
    setUserRole(services.identity, COMMAND_LINE, 'view', 'admin');
    setUserRole(services.identity, COMMAND_LINE, 'view', 'member');
    const [demoted] = await log('&action=role-changed');
    expect(demoted).toMatchObject({
      actor: null,
      address: null,
      requestId: null,
      target: { type: 'account', id: 'view', label: 'view@example.com' },
      detail: { from: 'admin', to: 'member' },
    });
  });

  it('cannot be changed or deleted, even in the database', () => {
    const sql = (services.db as unknown as { sql: { run(q: string): unknown } }).sql;
    expect(() => sql.run("UPDATE audit_events SET action = 'sign-in'")).toThrow(/append-only/);
    expect(() => sql.run('DELETE FROM audit_events')).toThrow(/append-only/);
  });

  it('pages newest first, and filters by time', async () => {
    const all = await log();
    const first = await ok<Page<AuditEvent>>(as.adm, 'GET', '/admin/audit?limit=3');
    expect(first.items).toEqual(all.slice(0, 3));
    const second = await ok<Page<AuditEvent>>(
      as.adm,
      'GET',
      `/admin/audit?limit=3&cursor=${first.nextCursor}`,
    );
    expect(second.items).toEqual(all.slice(3, 6));
    const future = new Date(Date.now() + 60_000).toISOString();
    expect(await log(`&since=${future}`)).toEqual([]);
    expect((await log(`&until=${future}`)).length).toBe(all.length);
    expect((await as.adm.call('GET', '/admin/audit?cursor=nope')).status).toBe(400);
  });

  it('is for administrators alone', async () => {
    for (const url of ['/admin/audit', '/admin/audit/export', '/admin/users', '/admin/settings']) {
      const refused = await as.own.call('GET', url);
      expect([refused.status, error(refused)], url).toEqual([
        403,
        'Only an administrator can do this.',
      ]);
    }
  });

  it('exports as CSV that a spreadsheet cannot run, and records the export', async () => {
    services.db.audit.add({
      actor: null,
      action: 'workspace-created',
      target: { type: 'workspace', id: 99, label: '=HYPERLINK("http://x","y")' },
    });
    const reply = await as.adm.call('GET', '/admin/audit/export?action=workspace-created');
    expect(reply.headers.get('content-disposition')).toMatch(
      /countersign-audit-\d{4}-\d{2}-\d{2}\.csv/,
    );
    const lines = reply.bytes.toString('utf8').trimEnd().split('\r\n');
    expect(lines[0]).toBe(
      'id,at,actor_id,actor_name,action,target_type,target_id,target_label,workspace_id,address,request_id,detail',
    );
    expect(lines.at(-1)).toContain(`"'=HYPERLINK(""http://x"",""y"")"`);
    const [exported] = await log('&action=audit-exported');
    expect(exported.detail).toMatchObject({
      events: lines.length - 1,
      action: 'workspace-created',
    });
    expect(csvField('-1')).toBe("'-1");
    expect(csvField(-1)).toBe('-1');
    expect(csvField('a,b')).toBe('"a,b"');
  });
});
