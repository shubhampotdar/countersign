/**
 * Identity (D4 to D7) on an installation with accounts: the first
 * administrator, signing in, the session cookie and when it ends, API tokens
 * and their scope, the cross-site check, the limits on attempts, invitations
 * and password-reset links.
 */
import { readFileSync } from 'node:fs';
import { afterAll, afterEach, beforeAll, describe, expect, it, vi } from 'vitest';
import { createPasswordReset } from '../../src/server/auth/accounts';
import { Passwords } from '../../src/server/auth/passwords';
import { ErrorBody } from '../../src/shared/api/common';
import type { Me } from '../../src/shared/api/identity';
import type { InvitationCreated } from '../../src/shared/api/invitations';
import {
  INVITATION_PATH,
  invitationLink,
  PASSWORD_RESET_PATH,
  passwordResetLink,
} from '../../src/shared/api/links';
import type { TokenCreated } from '../../src/shared/api/tokens';
import { tokenAdmits } from '../../src/server/auth/gate';
import { loadConfig } from '../../src/server/config';
import { allEndpoints } from './schema-walk';
import {
  ApiClient,
  CHEAP_PASSWORDS,
  openTestServices,
  type Reply,
  startTestServer,
  type TestServer,
  type TestServices,
  shown,
  PATIENT_TEST_MS,
} from './harness';

const DAY = 24 * 60 * 60 * 1000;
const ADMIN = { name: 'Ada Admin', email: 'ada@example.com', password: 'correct horse battery' };

let services: TestServices;
let server: TestServer;
let admin: ApiClient;
let workspaceId = 0;

beforeAll(async () => {
  services = openTestServices();
  server = await startTestServer(services);
  admin = new ApiClient(server);
  workspaceId = services.wf.createWorkspace('Deals', '').id;
}, PATIENT_TEST_MS);

afterAll(async () => {
  await server.close();
  services.close();
}, PATIENT_TEST_MS);

/** A write any signed-in person may make. */
const settings = (): string => `/workspaces/${workspaceId}/settings`;
const files = (): string => `/workspaces/${workspaceId}/files`;

let uploads = 0;

/** The sample model, under a name not used before in the workspace. */
function modelUpload(): FormData {
  const form = new FormData();
  const bytes = readFileSync('examples/Harbor Way Model - as sent.xlsx');
  form.append('file', new Blob([new Uint8Array(bytes)]), `Model ${++uploads}.xlsx`);
  return form;
}

afterEach(() => {
  vi.useRealTimers();
});

function error(reply: Reply): ErrorBody {
  return ErrorBody.parse(reply.json);
}

async function ok<T>(client: ApiClient, method: string, url: string, json?: unknown): Promise<T> {
  const reply = await client.call(method, url, { json });
  expect(reply.status, `${method} ${url}: ${JSON.stringify(reply.json)}`).toBe(200);
  return reply.json as T;
}

/** A browser signed in as `email`. */
async function signedIn(email: string, password: string): Promise<ApiClient> {
  const client = new ApiClient(server);
  await ok(client, 'POST', '/auth/sign-in', { email, password });
  return client;
}

/** An account made the way an operator makes one, with a password set. */
async function account(name: string, email: string, password: string): Promise<string> {
  const id = `u${services.db.users.all().length}`;
  services.db.users.insertAccount({
    id,
    name,
    title: '',
    team: '',
    initials: name[0],
    color: '#000',
    email,
    role: 'member',
    passwordHash: await services.identity.passwords.hash(password),
  });
  return id;
}

/** A script calling with an API token. */
const as = (token: string): ApiClient =>
  new ApiClient(server, { authorization: `Bearer ${token}` });

/** The administrator's browser changing a setting, with the headers a browser would add. */
const post = (headers: Record<string, string>): Promise<Reply> =>
  admin.call('PATCH', settings(), {
    json: { ...shown.settings(services, workspaceId), requireChecks: false },
    headers,
  });

const invite = (email: string, role = 'editor'): Promise<InvitationCreated> =>
  ok<InvitationCreated>(admin, 'POST', `/workspaces/${workspaceId}/invitations`, { email, role });

/** The token of an invitation link, after the #. */
const tokenOf = (created: InvitationCreated): string => String(created.link).split('#')[1];

describe('the first administrator', () => {
  it('cannot be anyone before setup, and setup checks the password', async () => {
    expect((await admin.call('GET', '/me')).status).toBe(401);
    expect((await admin.call('GET', '/bootstrap')).status).toBe(401);
    const short = await admin.call('POST', '/auth/setup', {
      json: { ...ADMIN, password: 'short' },
    });
    expect(short.status).toBe(400);
    expect(error(short).fields).toEqual([
      { path: 'password', message: 'must be at least 10 characters' },
    ]);
  });

  it('is made once, signed in at once, and setup is then refused', async () => {
    const me = await ok<Me>(admin, 'POST', '/auth/setup', ADMIN);
    expect(me.role).toBe('admin');
    // an administrator is not a member of a workspace until made one; the tests below write to this one
    services.db.members.put(workspaceId, me.id, 'owner');
    expect(await ok(admin, 'GET', '/instance')).toMatchObject({ setupRequired: false });
    const again = await new ApiClient(server).call('POST', '/auth/setup', {
      json: { ...ADMIN, email: 'eve@example.com' },
    });
    expect(again.status).toBe(409);
    // the hash is scrypt with its parameters, never the password
    const stored = services.db.users.passwordHash(me.id) ?? '';
    expect(stored).toMatch(/^scrypt\$1024\$8\$1\$/);
    expect(stored).not.toContain(ADMIN.password);
  });
});

describe('signing in', () => {
  it('sets an HttpOnly, SameSite=Lax cookie, and stores only its hash', async () => {
    const browser = new ApiClient(server);
    const reply = await browser.call('POST', '/auth/sign-in', {
      json: { email: 'ADA@example.com', password: ADMIN.password },
    });
    expect(reply.status).toBe(200);
    const cookie = reply.headers.getSetCookie()[0];
    expect(cookie).toMatch(
      /^countersign_session=[\w-]{43}; Path=\/; HttpOnly; SameSite=Lax; Max-Age=2592000$/,
    );
    const token = String(browser.cookie).split('=')[1];
    const rows = services.db.sessions.ofUser(String((reply.json as Me).id));
    expect(rows.some((row) => row.tokenHash.includes(token))).toBe(false);
    await ok(browser, 'POST', '/auth/sign-out');
    expect(browser.cookie).toBeUndefined();
  });

  it('says the same for a wrong password and an unknown address', async () => {
    const browser = new ApiClient(server);
    const wrong = await browser.call('POST', '/auth/sign-in', {
      json: { email: ADMIN.email, password: 'not the password' },
    });
    const unknown = await browser.call('POST', '/auth/sign-in', {
      json: { email: 'nobody@example.com', password: 'not the password' },
    });
    expect([wrong.status, unknown.status]).toEqual([401, 401]);
    expect(error(wrong).error).toBe(error(unknown).error);
    expect(browser.cookie).toBeUndefined();
  });

  it('limits attempts on an account from one address, and says when to try again', async () => {
    await account('Lim Ited', 'limited@example.com', 'the right password');
    const browser = new ApiClient(server);
    const attempt = () =>
      browser.call('POST', '/auth/sign-in', {
        json: { email: 'limited@example.com', password: 'a wrong password' },
      });
    for (let i = 0; i < 10; i++) expect((await attempt()).status).toBe(401);
    const refused = await attempt();
    expect(refused.status).toBe(429);
    expect(Number(refused.headers.get('retry-after'))).toBeGreaterThan(800);
    expect(error(refused).error).toMatch(
      /^Too many sign-in attempts for this account from this network address\. Try again in 15 minutes\.$/,
    );
    // even the right password waits
    const right = await browser.call('POST', '/auth/sign-in', {
      json: { email: 'limited@example.com', password: 'the right password' },
    });
    expect(right.status).toBe(429);
  });

  it('replaces a hash made with weaker parameters', async () => {
    const weak = new Passwords({ ...CHEAP_PASSWORDS, N: 2 ** 9 });
    const id = await account('Old Hash', 'old@example.com', 'an old password');
    services.db.users.setPasswordHash(id, await weak.hash('an old password'));
    await signedIn('old@example.com', 'an old password');
    expect(services.db.users.passwordHash(id)).toMatch(/^scrypt\$1024\$/);
  });
});

describe('sessions', () => {
  it('end after the idle timeout, and the cookie is dropped', async () => {
    vi.useFakeTimers({ toFake: ['Date'] });
    const browser = await signedIn(ADMIN.email, ADMIN.password);
    vi.setSystemTime(Date.now() + 13 * DAY);
    await ok(browser, 'GET', '/me');
    // used on day 13, so it lasts until day 27
    vi.setSystemTime(Date.now() + 13 * DAY);
    await ok(browser, 'GET', '/me');
    vi.setSystemTime(Date.now() + 15 * DAY);
    const ended = await browser.call('GET', '/me');
    expect(ended.status).toBe(401);
    expect(browser.cookie).toBeUndefined();
  });

  it('end 30 days after sign-in however much they are used', async () => {
    vi.useFakeTimers({ toFake: ['Date'] });
    const browser = await signedIn(ADMIN.email, ADMIN.password);
    for (let day = 10; day < 30; day += 10) {
      vi.setSystemTime(Date.now() + 10 * DAY);
      await ok(browser, 'GET', '/me');
    }
    vi.setSystemTime(Date.now() + 10 * DAY + 1000);
    expect((await browser.call('GET', '/me')).status).toBe(401);
  });

  it('other than this one end when the password changes; API tokens are kept', async () => {
    const id = await account('Pat Change', 'pat@example.com', 'first password');
    const phone = await signedIn('pat@example.com', 'first password');
    const laptop = await signedIn('pat@example.com', 'first password');
    const made = (await ok(laptop, 'POST', '/me/tokens', {
      name: 'Nightly export',
      scope: 'read',
      expiresAt: null,
    })) as { secret: string };
    const wrong = await laptop.call('POST', '/me/password', {
      json: { currentPassword: 'not it at all', newPassword: 'second password' },
    });
    // 400, never 401: the web app signs out on a 401, and a mistyped password must not end the session
    expect(wrong.status).toBe(400);
    expect(error(wrong).fields).toEqual([{ path: 'currentPassword', message: 'is not right' }]);
    await ok(laptop, 'POST', '/me/password', {
      currentPassword: 'first password',
      newPassword: 'second password',
    });
    expect((await phone.call('GET', '/me')).status).toBe(401);
    await ok(laptop, 'GET', '/me');
    expect(services.db.sessions.ofUser(id)).toHaveLength(1);
    // the tokens were made by the person, and are seen and revoked on the same page
    const script = new ApiClient(server, { authorization: `Bearer ${made.secret}` });
    expect((await script.call('GET', '/me')).status).toBe(200);
    await signedIn('pat@example.com', 'second password');
  });

  it('follow the base URL as a browser reads it: its origin for the cross-site check, its scheme for Secure', async () => {
    for (const [setting, origin, secure] of [
      ['HTTP://Intranet:80/', 'http://intranet', false],
      ['HTTPS://Countersign.Example.com', 'https://countersign.example.com', true],
    ] as const) {
      const site = await startTestServer(services, {
        baseUrl: loadConfig({ COUNTERSIGN_BASE_URL: setting }).baseUrl,
      });
      try {
        const reply = await new ApiClient(site).call('POST', '/auth/sign-in', {
          json: { email: ADMIN.email, password: ADMIN.password },
          headers: { origin },
        });
        expect(reply.status, setting).toBe(200);
        expect(reply.headers.getSetCookie()[0].endsWith('; Secure'), setting).toBe(secure);
        const elsewhere = await new ApiClient(site).call('POST', '/auth/sign-in', {
          json: { email: ADMIN.email, password: ADMIN.password },
          headers: { origin: site.origin },
        });
        expect(elsewhere.status, setting).toBe(403);
      } finally {
        await site.close();
      }
    }
  });

  it('are Secure, with the __Host- prefix, when the app is served over HTTPS', async () => {
    const https = await startTestServer(services, { baseUrl: 'https://countersign.example.com' });
    try {
      const browser = new ApiClient(https);
      const reply = await browser.call('POST', '/auth/sign-in', {
        json: { email: ADMIN.email, password: ADMIN.password },
      });
      expect(reply.headers.getSetCookie()[0]).toMatch(/^__Host-countersign_session=.*; Secure$/);
      await ok(browser, 'GET', '/me');
    } finally {
      await https.close();
    }
  });
});

// D7: members, invitations, tokens, sessions, passwords, the account, settings and rules, and
// creating a workspace
const governing = (e: { group: string; method: string; path: string }): boolean =>
  ['members', 'invitations', 'tokens', 'sessions', 'webhooks'].includes(e.group) ||
  (e.method === 'POST' && e.path === '/workspaces') ||
  /^\/me(\/password|\/notification-preferences)?$|^\/workspaces\/:id\/(settings|rules|webhooks)|^\/admin\//.test(
    e.path,
  ) ||
  // key outputs decide which approvals the impact rule asks for: they are rules too
  (e.method !== 'GET' && /^\/files\/:id\/key-outputs$|^\/key-outputs\/:id$/.test(e.path)) ||
  // and so do the reviewers asked by default (D21)
  e.path === '/files/:id/default-reviewers';

describe('API tokens', () => {
  let read: TokenCreated;
  let write: TokenCreated;

  beforeAll(async () => {
    read = await ok(admin, 'POST', '/me/tokens', {
      name: 'Reader',
      scope: 'read',
      expiresAt: null,
    });
    write = await ok(admin, 'POST', '/me/tokens', {
      name: 'Writer',
      scope: 'write',
      expiresAt: null,
    });
  }, PATIENT_TEST_MS);

  it('act as their owner, and a read token only reads', async () => {
    expect(await ok<Me>(as(read.secret), 'GET', '/me')).toMatchObject({ email: ADMIN.email });
    const refused = await as(read.secret).call('POST', files(), { form: modelUpload() });
    expect(refused.status).toBe(403);
    expect(error(refused).error).toMatch(/can only read/);
    expect((await as(write.secret).call('POST', files(), { form: modelUpload() })).status).toBe(
      200,
    );
    expect(services.db.apiTokens.get(read.token.id)?.lastUsedAt).not.toBeNull();
  });

  it('cannot manage sessions, tokens or passwords', async () => {
    for (const [method, url] of [
      ['GET', '/me/tokens'],
      ['POST', '/me/sessions/end-others'],
      ['PATCH', '/me'],
    ] as const) {
      const reply = await as(write.secret).call(method, url, method === 'GET' ? {} : { json: {} });
      expect(reply.status, `${method} ${url}`).toBe(403);
    }
  });

  it('cannot change who has access or what the rules are', async () => {
    for (const [method, url, json] of [
      ['GET', `/workspaces/${workspaceId}/invitations`, undefined],
      [
        'POST',
        `/workspaces/${workspaceId}/invitations`,
        { email: 'x@example.com', role: 'viewer' },
      ],
      ['PATCH', settings(), { ...shown.settings(services, workspaceId), requireChecks: false }],
      ['POST', '/files/999999/key-outputs', { sheet: 'S', r: 1, c: 1, label: 'IRR' }],
      ['DELETE', '/key-outputs/999999', undefined],
    ] as const) {
      const reply = await as(write.secret).call(method, url, json === undefined ? {} : { json });
      expect(reply.status, `${method} ${url}`).toBe(403);
      expect(error(reply).error).toMatch(/An API token cannot do this/);
    }
    expect(services.db.workspaces.get(workspaceId)?.requireChecks).toBe(true);
  });

  it('work within the workflow, and the contract marks everything else as needing a session', () => {
    // reads the workflow needs: who can be asked to review
    const workflowReads = new Set(['GET /workspaces/:id/members', 'GET /people', 'GET /me']);
    const wrong = allEndpoints()
      .filter((e) => {
        const key = `${e.method} ${e.path}`;
        // every write a person can make without signing in is about identity: never a token's
        const workflow =
          e.access === 'public' ? e.method === 'GET' : !governing(e) || workflowReads.has(key);
        return tokenAdmits(e, 'write') !== workflow;
      })
      .map((e) => `${e.method} ${e.path} (${e.access})`);
    expect(wrong).toEqual([]);
  });

  it('cannot accept an invitation, or make any other write anyone may make signed out', async () => {
    const token = tokenOf(await invite('reader@example.com', 'owner'));
    for (const secret of [read.secret, write.secret]) {
      const reply = await as(secret).call('POST', '/invitations/accept', {
        json: { token, name: 'Reader', password: 'a reader password' },
        headers: { origin: 'https://elsewhere.example' },
      });
      expect(reply.status).toBe(403);
      expect(error(reply).error).toMatch(/An API token cannot do this/);
    }
    expect(services.db.users.byEmail('reader@example.com')).toBeUndefined();
  });

  it('stop working when their owner’s password is reset', async () => {
    const id = await account('Reset Me', 'reset-me@example.com', 'the old password');
    const browser = await signedIn('reset-me@example.com', 'the old password');
    const { secret } = await ok<TokenCreated>(browser, 'POST', '/me/tokens', {
      name: 'Kept',
      scope: 'write',
      expiresAt: null,
    });
    expect((await as(secret).call('GET', '/me')).status).toBe(200);
    const link = createPasswordReset(services.identity, id, server.origin).link.split('#')[1];
    await ok(new ApiClient(server), 'POST', '/auth/password-reset/complete', {
      token: link,
      password: 'the new password',
    });
    expect((await as(secret).call('GET', '/me')).status).toBe(401);
  });

  it('are refused when wrong, revoked or expired, with 401 and not as nobody', async () => {
    const wrongSecret = write.secret.replace(/.$/, (c) => (c === 'A' ? 'B' : 'A'));
    for (const token of ['csk_1_short', wrongSecret, 'something-else'])
      expect((await as(token).call('GET', '/me')).status, token).toBe(401);
    const brief = await ok<TokenCreated>(admin, 'POST', '/me/tokens', {
      name: 'Brief',
      scope: 'read',
      expiresAt: new Date(Date.now() + DAY).toISOString(),
    });
    vi.useFakeTimers({ toFake: ['Date'] });
    vi.setSystemTime(Date.now() + 2 * DAY);
    expect((await as(brief.secret).call('GET', '/me')).status).toBe(401);
    vi.useRealTimers();
    await ok(admin, 'DELETE', `/me/tokens/${read.token.id}`);
    expect((await as(read.secret).call('GET', '/me')).status).toBe(401);
    const past = await admin.call('POST', '/me/tokens', {
      json: { name: 'Past', scope: 'read', expiresAt: '2020-01-01T00:00:00.000Z' },
    });
    expect(past.status).toBe(400);
  });

  it('are exempt from the cross-site check, which a browser cannot get around', async () => {
    const crossSite = { origin: 'https://elsewhere.example', 'sec-fetch-site': 'cross-site' };
    const withToken = await as(write.secret).call('POST', files(), {
      form: modelUpload(),
      headers: crossSite,
    });
    expect(withToken.status).toBe(200);
    const withCookie = await admin.call('PATCH', settings(), {
      json: { ...shown.settings(services, workspaceId), requireChecks: false },
      headers: crossSite,
    });
    expect(withCookie.status).toBe(403);
    expect(error(withCookie).error).toMatch(/came from another site/);
  });
});

describe('the cross-site check', () => {
  it('is skipped only for a request an API token authenticated, never for a header that looks like one', async () => {
    const foreign = { origin: 'https://elsewhere.example' };
    for (const authorization of ['Bearer a b', 'Bearer', 'Basic YWRhOnB3', 'csk_1_x']) {
      const reply = await post({ ...foreign, authorization });
      expect(reply.status, authorization).toBe(401);
      expect(error(reply).error, authorization).toMatch(/Authorization header/);
    }
    expect(services.db.workspaces.get(workspaceId)?.requireChecks).toBe(true);
  });

  it('lets through the app itself, and clients that are not browsers', async () => {
    expect((await post({ 'sec-fetch-site': 'same-origin' })).status).toBe(200);
    expect((await post({ origin: server.origin })).status).toBe(200);
    expect((await post({})).status).toBe(200);
  });

  it('refuses other sites, and a sign-in from one', async () => {
    expect((await post({ 'sec-fetch-site': 'same-site' })).status).toBe(403);
    expect((await post({ origin: 'http://127.0.0.1:1' })).status).toBe(403);
    expect((await post({ origin: 'null' })).status).toBe(403);
    const signIn = await new ApiClient(server).call('POST', '/auth/sign-in', {
      json: { email: ADMIN.email, password: ADMIN.password },
      headers: { 'sec-fetch-site': 'cross-site' },
    });
    expect(signIn.status).toBe(403);
  });

  it('never stops reading', async () => {
    expect(
      (await admin.call('GET', '/me', { headers: { 'sec-fetch-site': 'cross-site' } })).status,
    ).toBe(200);
  });
});

describe('invitations', () => {
  it('link to the app, with the token after # so no server log sees it', async () => {
    const created = await invite('new@example.com');
    expect(created.link).toMatch(new RegExp(`^${server.origin}/invite#[\\w-]{43}$`));
    // the web app routes the same constant the server builds from
    const { origin, pathname, hash } = new URL(String(created.link));
    expect([origin, pathname]).toEqual([server.origin, INVITATION_PATH]);
    expect(invitationLink(server.origin, hash.slice(1))).toBe(created.link);
  });

  it('are built from the contract, whatever the base URL ends with', () => {
    expect(invitationLink('https://cs.example.com/', 'a-b_c')).toBe(
      'https://cs.example.com/invite#a-b_c',
    );
    expect(passwordResetLink('http://127.0.0.1:4300', 'x')).toBe(
      `http://127.0.0.1:4300${PASSWORD_RESET_PATH}#x`,
    );
  });

  it('need the account signed in when the address has one', async () => {
    await account('Has Account', 'has@example.com', 'has a password');
    const token = tokenOf(await invite('has@example.com', 'reviewer'));
    const stranger = new ApiClient(server);
    expect(await ok(stranger, 'POST', '/invitations/lookup', { token })).toMatchObject({
      accountExists: true,
      role: 'reviewer',
      workspace: { id: workspaceId, name: 'Deals' },
    });
    expect((await stranger.call('POST', '/invitations/accept', { json: { token } })).status).toBe(
      401,
    );
    expect((await admin.call('POST', '/invitations/accept', { json: { token } })).status).toBe(403);
    const owner = await signedIn('has@example.com', 'has a password');
    const accepted = await ok<{ me: Me }>(owner, 'POST', '/invitations/accept', { token });
    expect(services.db.members.get(workspaceId, accepted.me.id)?.role).toBe('reviewer');
    // used once
    expect((await owner.call('POST', '/invitations/accept', { json: { token } })).status).toBe(404);
    // and the member cannot be invited again
    const again = await admin.call('POST', `/workspaces/${workspaceId}/invitations`, {
      json: { email: 'has@example.com', role: 'viewer' },
    });
    expect(again.status).toBe(409);
  });

  it('ask a new person for a name and password, and expire after seven days', async () => {
    const token = tokenOf(await invite('late@example.com'));
    const late = new ApiClient(server);
    const missing = await late.call('POST', '/invitations/accept', { json: { token } });
    expect(error(missing).fields?.map((f) => f.path)).toEqual(['name', 'password']);
    vi.useFakeTimers({ toFake: ['Date'] });
    vi.setSystemTime(Date.now() + 8 * DAY);
    const expired = await late.call('POST', '/invitations/accept', {
      json: { token, name: 'Late Comer', password: 'late password' },
    });
    expect(expired.status).toBe(404);
  });

  it('show as expired in the list, and a new one replaces the old', async () => {
    vi.useFakeTimers({ toFake: ['Date'] });
    vi.setSystemTime(Date.now() + 8 * DAY);
    const list = await ok<{ items: Array<{ email: string; status: string }> }>(
      admin,
      'GET',
      `/workspaces/${workspaceId}/invitations`,
    );
    expect(list.items.find((i) => i.email === 'late@example.com')?.status).toBe('expired');
    await invite('late@example.com');
    const again = await ok<{ items: Array<{ email: string; status: string }> }>(
      admin,
      'GET',
      `/workspaces/${workspaceId}/invitations`,
    );
    expect(again.items.filter((i) => i.email === 'late@example.com').map((i) => i.status)).toEqual([
      'pending',
    ]);
  });
});

describe('password-reset links', () => {
  it('work once, end every session, and sign the person in', async () => {
    const id = await account('Forgot Ful', 'forgot@example.com', 'forgotten password');
    const old = await signedIn('forgot@example.com', 'forgotten password');
    const token = createPasswordReset(services.identity, id, server.origin).link.split('#')[1];
    const browser = new ApiClient(server);
    await ok(browser, 'POST', '/auth/password-reset/complete', {
      token,
      password: 'remembered password',
    });
    expect((await old.call('GET', '/me')).status).toBe(401);
    await ok(browser, 'GET', '/me');
    const twice = await browser.call('POST', '/auth/password-reset/complete', {
      json: { token, password: 'another password' },
    });
    expect(twice.status).toBe(404);
  });

  it('expire after a day', async () => {
    const id = String(services.db.users.byEmail('forgot@example.com')?.id);
    const token = createPasswordReset(services.identity, id, server.origin).link.split('#')[1];
    vi.useFakeTimers({ toFake: ['Date'] });
    vi.setSystemTime(Date.now() + DAY + 1000);
    const late = await new ApiClient(server).call('POST', '/auth/password-reset/lookup', {
      json: { token },
    });
    expect(late.status).toBe(404);
  });
});

describe('outside the demo', () => {
  it('has no demo routes', async () => {
    expect((await admin.call('POST', '/demo/sign-in', { json: {} })).status).toBe(404);
    expect((await admin.call('GET', '/demo-files')).status).toBe(404);
  });
});
