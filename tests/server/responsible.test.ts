/**
 * Accounts and workspaces one person makes count as that person's for the engine's share
 * (auth/responsible.ts): who invited each account and who created each workspace is kept, the
 * person responsible is the root of that chain up to an account an administrator made or invited,
 * the API names that person to the pool, and a member may create only so many workspaces.
 */
import { afterAll, beforeAll, describe, expect, it, vi } from 'vitest';
import { accountRoot, workspaceGroup } from '../../src/server/auth/responsible';
import { currentRequest } from '../../src/server/work/request-context';
import { makeXlsx } from '../helpers';
import {
  ApiClient,
  openTestServices,
  PATIENT_TEST_MS,
  startTestServer,
  type TestServer,
  type TestServices,
} from './harness';

let s: TestServices;
let server: TestServer;
const PASSWORD = 'a long password';
const as: Record<string, ApiClient> = {};

/** An account an administrator made (no inviter), signed in. */
async function made(id: string, role: 'admin' | 'member' = 'member'): Promise<void> {
  s.db.users.insertAccount({
    id,
    name: id,
    title: '',
    team: '',
    initials: id[0].toUpperCase(),
    color: '#000',
    email: `${id}@example.com`,
    role,
    passwordHash: await s.identity.passwords.hash(PASSWORD),
  });
  as[id] = new ApiClient(server);
  const signed = await as[id].call('POST', '/auth/sign-in', {
    json: { email: `${id}@example.com`, password: PASSWORD },
  });
  expect(signed.status).toBe(200);
}

/** `inviter` invites `email` to their workspace `ws`; the invitee accepts, making an account. */
async function invited(inviter: string, ws: number, name: string): Promise<string> {
  const created = await as[inviter].call('POST', `/workspaces/${ws}/invitations`, {
    json: { email: `${name}@example.com`, role: 'editor' },
  });
  expect(created.status, JSON.stringify(created.json)).toBe(200);
  const token = String((created.json as { link: string }).link).split('#')[1];
  as[name] = new ApiClient(server);
  const accepted = await as[name].call('POST', '/invitations/accept', {
    json: { token, name, password: PASSWORD },
  });
  expect(accepted.status, JSON.stringify(accepted.json)).toBe(200);
  return (accepted.json as { me: { id: string } }).me.id;
}

/** `who` creates a workspace through the API. */
async function create(who: string, name: string): Promise<number> {
  const reply = await as[who].call('POST', '/workspaces', { json: { name, description: '' } });
  expect(reply.status, JSON.stringify(reply.json)).toBe(200);
  return (reply.json as { id: number }).id;
}

beforeAll(async () => {
  s = openTestServices({ workspacesPerPerson: 3 });
  server = await startTestServer(s);
  await made('root', 'admin');
  await made('bob');
}, PATIENT_TEST_MS);

afterAll(async () => {
  await server.close();
  s.close();
}, PATIENT_TEST_MS);

describe('the person responsible', () => {
  let ids: Record<string, string> = {};
  let spaces: Record<string, number> = {};

  beforeAll(async () => {
    const bobs = await create('bob', 'Bob’s');
    const carl = await invited('bob', bobs, 'carl');
    const carls = await create('carl', 'Carl’s');
    const dan = await invited('carl', carls, 'dan');
    const roots = await create('root', 'Root’s');
    const eve = await invited('root', roots, 'eve');
    const seeded = s.wf.createWorkspace('Seeded', '', { members: { bob: 'owner' } }).id;
    ids = { carl, dan, eve };
    spaces = { bobs, carls, roots, seeded };
  }, PATIENT_TEST_MS);

  it('keeps who invited each account and who created each workspace', () => {
    expect(s.db.users.maker(ids.carl)?.invitedBy).toBe('bob');
    expect(s.db.users.maker(ids.dan)?.invitedBy).toBe(ids.carl);
    expect(s.db.users.maker('bob')?.invitedBy).toBeNull();
    expect(s.db.workspaces.createdBy(spaces.carls)).toBe(ids.carl);
    expect(s.db.workspaces.createdBy(spaces.seeded)).toBeNull();
  });

  it('is the root of the invitations, up to an account an administrator made or invited', () => {
    expect(accountRoot(s.db, 'bob')).toBe('bob');
    expect(accountRoot(s.db, ids.carl)).toBe('bob');
    expect(accountRoot(s.db, ids.dan)).toBe('bob');
    // an administrator's invitation starts a root of its own, as an account they make does
    expect(accountRoot(s.db, ids.eve)).toBe(ids.eve);
    expect(accountRoot(s.db, 'root')).toBe('root');
  });

  it('is the creator’s root for a member’s workspace, and none for an administrator’s or the seed’s', () => {
    expect(workspaceGroup(s.db, spaces.bobs)).toBe('r:bob');
    expect(workspaceGroup(s.db, spaces.carls)).toBe('r:bob');
    expect(workspaceGroup(s.db, spaces.roots)).toBe(`w:${spaces.roots}`);
    expect(workspaceGroup(s.db, spaces.seeded)).toBe(`w:${spaces.seeded}`);
  });

  it('is named to the engine by the API, for the account and for the workspace', async () => {
    const file = await s.wf.addFile(
      spaces.carls,
      'Rent.xlsx',
      await makeXlsx({ S: [['Rent', 1]] }),
      ids.carl,
    );
    const seen: Array<{ line?: string; group?: string }> = [];
    const run = s.wf.engine.run.bind(s.wf.engine);
    const spy = vi.spyOn(s.wf.engine, 'run').mockImplementation((name, args) => {
      const request = currentRequest();
      seen.push({ line: request?.line, group: request?.group });
      return run(name, args);
    });
    try {
      const reply = await as.dan.call(
        'GET',
        `/versions/${file.mainVersionId}/sheet-window?rows=5&cols=5`,
      );
      expect(reply.status, JSON.stringify(reply.json)).toBe(200);
    } finally {
      spy.mockRestore();
    }
    // dan, whom carl invited, whom bob invited, in carl's workspace: all bob's
    expect(seen).toContainEqual({ line: 'r:bob', group: 'r:bob' });
  });
});

describe('workspaces a member creates', () => {
  it('are so many in all; an administrator creates as many as they like', async () => {
    await made('fay');
    for (let i = 0; i < 3; i++) await create('fay', `Fay ${i}`);
    const refused = await as.fay.call('POST', '/workspaces', {
      json: { name: 'One more', description: '' },
    });
    expect(refused.status).toBe(403);
    expect(JSON.stringify(refused.json)).toContain('COUNTERSIGN_WORKSPACES_PER_PERSON');
    for (let i = 0; i < 4; i++) await create('root', `Root ${i}`);
  });
});
