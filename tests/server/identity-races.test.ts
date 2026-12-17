/**
 * Identity under pressure: requests that arrive together (first-run setup,
 * a reset link, an invitation), setup after an operator made the
 * administrator, and sign-in doing the same work for an address that has no
 * account as for one that has.
 */
import { afterEach, beforeEach, describe, expect, it } from 'vitest';
import { createAccount, createPasswordReset } from '../../src/server/auth/accounts';
import { createInvitation } from '../../src/server/auth/invitations';
import { PASSWORD_COST, Passwords } from '../../src/server/auth/passwords';
import {
  ApiClient,
  openTestServices,
  type Reply,
  startTestServer,
  type TestServer,
  type TestServices,
  PATIENT_TEST_MS,
} from './harness';

let services: TestServices;
let server: TestServer;

beforeEach(async () => {
  services = openTestServices();
  server = await startTestServer(services);
}, PATIENT_TEST_MS);

afterEach(async () => {
  await server.close();
  services.close();
}, PATIENT_TEST_MS);

/**
 * Hold each password hash until `n` are waiting (or a moment has passed), so
 * `n` requests are surely past their first checks before any of them writes.
 */
function together(n: number): void {
  const { passwords } = services.identity;
  const hash = passwords.hash.bind(passwords);
  let waiting: Array<() => void> = [];
  const release = (): void => {
    for (const go of waiting) go();
    waiting = [];
  };
  passwords.hash = async (password) => {
    await new Promise<void>((resolve) => {
      waiting.push(resolve);
      if (waiting.length === n) release();
      else setTimeout(release, 300);
    });
    return hash(password);
  };
}

const statuses = (replies: Reply[]): number[] => replies.map((r) => r.status).toSorted();

const ADA = { name: 'Ada Admin', email: 'ada@example.com', password: 'correct horse battery' };

describe('first-run setup', () => {
  it('makes one administrator when two ask at once', async () => {
    together(2);
    const replies = await Promise.all(
      ['ada@example.com', 'eve@example.com'].map((email) =>
        new ApiClient(server).call('POST', '/auth/setup', { json: { ...ADA, email } }),
      ),
    );
    expect(statuses(replies)).toEqual([200, 409]);
    expect(services.db.users.countAdmins()).toBe(1);
  });

  it('is closed once an operator has made an administrator, password or not', async () => {
    await createAccount(services.identity, {
      name: 'Ops Admin',
      email: 'ops@example.com',
      role: 'admin',
      password: null,
    });
    const visitor = new ApiClient(server);
    expect((await visitor.call('GET', '/instance')).json).toMatchObject({ setupRequired: false });
    const setup = await visitor.call('POST', '/auth/setup', { json: ADA });
    expect(setup.status).toBe(409);
    expect(services.db.users.byEmail(ADA.email)).toBeUndefined();
  });
});

describe('a password-reset link', () => {
  it('works for one of two people using it at once; the other is told it does not work', async () => {
    const id = await createAccount(services.identity, { ...ADA, role: 'admin' });
    const token = createPasswordReset(services.identity, id, server.origin).link.split('#')[1];
    together(2);
    const browsers = [new ApiClient(server), new ApiClient(server)];
    const replies = await Promise.all(
      browsers.map((browser, i) =>
        browser.call('POST', '/auth/password-reset/complete', {
          json: { token, password: `new password ${i}` },
        }),
      ),
    );
    expect(statuses(replies)).toEqual([200, 404]);
    const winner = replies.findIndex((r) => r.status === 200);
    // the winner's password is the one that holds, and only the winner was signed in
    expect(browsers.map((b) => b.cookie !== undefined)).toEqual([winner === 0, winner === 1]);
    const signIn = await new ApiClient(server).call('POST', '/auth/sign-in', {
      json: { email: ADA.email, password: `new password ${winner}` },
    });
    expect(signIn.status).toBe(200);
  });
});

describe('an invitation', () => {
  it('makes one account when three accept it at once, and tells the others 409', async () => {
    const adminId = await createAccount(services.identity, { ...ADA, role: 'admin' });
    const workspace = services.wf.createWorkspace('Deals', '', { owner: adminId });
    const { link } = await createInvitation(
      services.identity,
      adminId,
      workspace.id,
      { email: 'new@example.com', role: 'editor' },
      server.origin,
    );
    const token = String(link).split('#')[1];
    together(3);
    const replies = await Promise.all(
      [0, 1, 2].map((i) =>
        new ApiClient(server).call('POST', '/invitations/accept', {
          json: { token, name: `New ${i}`, password: 'a new password' },
        }),
      ),
    );
    expect(statuses(replies)).toEqual([200, 409, 409]);
    const joined = services.db.users.byEmail('new@example.com');
    expect(services.db.members.get(workspace.id, joined?.id ?? '')?.role).toBe('editor');
  });
});

describe('signing in', () => {
  it('derives a key for an address with no account, as for a wrong password', async () => {
    const { passwords } = services.identity;
    await createAccount(services.identity, { ...ADA, role: 'admin' });
    const attempt = async (email: string): Promise<number> => {
      const before = passwords.derivations;
      const reply = await new ApiClient(server).call('POST', '/auth/sign-in', {
        json: { email, password: 'not the password' },
      });
      expect(reply.status).toBe(401);
      return passwords.derivations - before;
    };
    // the first unknown address also makes the decoy it is compared with
    await attempt('warm@example.com');
    expect([await attempt(ADA.email), await attempt('nobody@example.com')]).toEqual([1, 1]);
  });
});

describe('the production password cost', () => {
  it('is scrypt with N = 2^17, r = 8, p = 1, and the server uses it unless a test lowers it', async () => {
    expect(PASSWORD_COST).toEqual({ N: 2 ** 17, r: 8, p: 1 });
    expect(await new Passwords().hash('a long enough password')).toMatch(/^scrypt\$131072\$8\$1\$/);
  });
});
