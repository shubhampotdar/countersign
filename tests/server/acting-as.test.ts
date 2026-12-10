/**
 * Who a browser tab is acting as is pinned, as everything else it shows is.
 * The cookie is the browser's, not the tab's: sign out in one tab and in as
 * someone else, and another tab still shows the first person. So every answer
 * names the person it was for (`Countersign-User`, absent when signed out),
 * and a request that says who its tab shows (`Countersign-Acting-As`) is
 * refused when that is not who is signed in: 409 `signed_in_as_another`,
 * before any other check, with nothing written or audited.
 *
 * The routes come from the router, in a real instance and in the demo.
 */
import { afterAll, beforeAll, describe, expect, it } from 'vitest';
import { apiRoutes } from '../../src/server/api/index';
import { createAccount } from '../../src/server/auth/accounts';
import { sessionCookieName } from '../../src/server/auth/cookies';
import { startSession } from '../../src/server/auth/sessions';
import { ACTING_AS_HEADER, USER_HEADER } from '../../src/shared/api/common';
import { makeXlsx } from '../helpers';
import {
  addPeople,
  ApiClient,
  openTestServices,
  type Reply,
  startTestServer,
  type TestServer,
  type TestServices,
} from './harness';

const PASSWORD = 'a long password';
const CLIENT = { address: '127.0.0.1', device: 'test' };

interface World {
  s: TestServices;
  server: TestServer;
  routes: Array<{ method: string; path: string }>;
}

const worlds: Record<'real' | 'demo', World> = {} as never;
let marcus = '';
let elena = '';

beforeAll(async () => {
  for (const demo of [false, true]) {
    const s = openTestServices({ demo });
    if (demo) addPeople(s, [['priya', 'Priya', 'Analyst']]);
    const server = await startTestServer(s);
    const routes = apiRoutes({
      ...s,
      examplesDir: 'examples',
      maxUploadBytes: 1,
      version: '0',
    }).map((r) => ({ method: r.endpoint.method, path: r.endpoint.path }));
    worlds[demo ? 'demo' : 'real'] = { s, server, routes };
  }
  const { s } = worlds.real;
  marcus = await createAccount(s.identity, {
    name: 'Marcus',
    email: 'marcus@example.com',
    role: 'admin',
    password: PASSWORD,
  });
  elena = await createAccount(s.identity, {
    name: 'Elena',
    email: 'elena@example.com',
    role: 'member',
    password: PASSWORD,
  });
});

afterAll(async () => {
  for (const { s, server } of Object.values(worlds)) {
    await server.close();
    await s.close();
  }
});

/** A browser signed in as `userId`, with a session of its own. */
function browserOf(w: World, userId: string): ApiClient {
  const client = new ApiClient(w.server);
  client.cookie = `${sessionCookieName(false)}=${startSession(w.s.identity, userId, CLIENT).token}`;
  return client;
}

/** A URL for a route: any id will do, the answers here come before anything is looked up. */
const urlOf = (path: string): string =>
  path.replace(/:key\b/, 'a-key-of-sixteen-or-more').replace(/:\w+/g, '1');

const send = (client: ApiClient, method: string, path: string, headers: Record<string, string>) =>
  client.call(method, urlOf(path), {
    headers,
    ...(method === 'GET' ? {} : { json: {} }),
  });

type Sql = { all<T>(sql: string): T[] };
/** Every table, as it is now: what a refused request must leave alone. */
function snapshot(s: TestServices): string {
  const sql = (s.db as unknown as { sql: Sql }).sql;
  return JSON.stringify(
    sql
      .all<{ name: string }>("SELECT name FROM sqlite_master WHERE type = 'table'")
      .filter(({ name }) => name !== 'sessions')
      .map(({ name }) => [name, sql.all(`SELECT * FROM "${name}"`)]),
  );
}

const refusedAsAnother = (reply: Reply, what: string): void => {
  expect(reply.status, `${what}: ${JSON.stringify(reply.json)}`).toBe(409);
  expect((reply.json as { code: string }).code, what).toBe('signed_in_as_another');
};

describe('a request that says who its tab shows', () => {
  for (const mode of ['real', 'demo'] as const)
    it(`is refused on every route, writing nothing, when that is not who is signed in (${mode})`, async () => {
      const w = worlds[mode];
      const browser =
        mode === 'real' ? browserOf(w, elena) : await new ApiClient(w.server).demoSignIn('priya');
      const before = snapshot(w.s);
      for (const { method, path } of w.routes) {
        const what = `${method} ${path}`;
        refusedAsAnother(
          await send(browser, method, path, { [ACTING_AS_HEADER]: 'someone-else' }),
          what,
        );
      }
      expect(snapshot(w.s)).toBe(before);
    });

  it('changes nothing when nobody is signed in: the answer is the one without it', async () => {
    // a tab whose session ended keeps its page and signs in again (401 where a sign-in is needed)
    const w = worlds.real;
    for (const { method, path } of w.routes) {
      const what = `${method} ${path}`;
      const plain = await send(new ApiClient(w.server), method, path, {});
      const shown = await send(new ApiClient(w.server), method, path, {
        [ACTING_AS_HEADER]: 'someone-who-signed-out',
      });
      expect(shown.status, what).toBe(plain.status);
      expect((shown.json as { code?: string } | undefined)?.code, what).toBe(
        (plain.json as { code?: string } | undefined)?.code,
      );
    }
  });

  it('goes through when it is who is signed in, and without the header as ever', async () => {
    const w = worlds.real;
    const browser = browserOf(w, elena);
    expect(
      (await browser.call('GET', '/me', { headers: { [ACTING_AS_HEADER]: elena } })).status,
    ).toBe(200);
    expect((await browser.call('GET', '/me')).status).toBe(200);
  });

  it('holds for an API token as for a session: checked against the token’s owner', async () => {
    const w = worlds.real;
    const made = (await browserOf(w, marcus).call('POST', '/me/tokens', {
      json: { name: 'Nightly', scope: 'read', expiresAt: null },
    })) as Reply;
    const script = new ApiClient(w.server, {
      authorization: `Bearer ${(made.json as { secret: string }).secret}`,
    });
    const own = await script.call('GET', '/me', { headers: { [ACTING_AS_HEADER]: marcus } });
    expect(own.status).toBe(200);
    expect(own.headers.get(USER_HEADER)).toBe(marcus);
    refusedAsAnother(
      await script.call('GET', '/me', { headers: { [ACTING_AS_HEADER]: elena } }),
      'a token',
    );
  });

  it('cannot replay another person’s write, or read what became of their key', async () => {
    const w = worlds.real;
    const { wf } = w.s;
    const ws = wf.createWorkspace('Deals', '', {
      members: { [marcus]: 'owner', [elena]: 'owner' },
    });
    const file = await wf.addFile(ws.id, 'Book.xlsx', await makeXlsx({ S: [[1]] }), marcus);
    const draft = wf.startDraft(file.id, 'd', marcus);
    const key = 'a-save-made-in-marcuss-tab';
    const body = {
      edits: [{ kind: 'set', sheet: 'S', addr: 'A1', input: '2' }],
      message: 'm',
      headVersionId: wf.draft(draft.id).headVersionId,
    };
    const saved = await browserOf(w, marcus).call('POST', `/drafts/${draft.id}/edits`, {
      json: body,
      headers: { 'Idempotency-Key': key, [ACTING_AS_HEADER]: marcus },
    });
    expect(saved.status).toBe(200);
    // Marcus's tab, after Elena signed in in another: the retry and the question are refused
    const tab = browserOf(w, elena);
    const versions = w.s.db.versions.countInDraft(draft.id);
    refusedAsAnother(
      await tab.call('POST', `/drafts/${draft.id}/edits`, {
        json: body,
        headers: { 'Idempotency-Key': key, [ACTING_AS_HEADER]: marcus },
      }),
      'the retry',
    );
    refusedAsAnother(
      await tab.call('GET', `/idempotency/${key}`, { headers: { [ACTING_AS_HEADER]: marcus } }),
      'the key',
    );
    expect(w.s.db.versions.countInDraft(draft.id)).toBe(versions);
  });
});

describe('every answer', () => {
  for (const mode of ['real', 'demo'] as const)
    it(`names who it was for when signed in, and nobody when signed out (${mode})`, async () => {
      const w = worlds[mode];
      for (const { method, path } of w.routes) {
        // ending the session is the one answer that names nobody (below)
        if (path === '/auth/sign-out') continue;
        const what = `${method} ${path}`;
        // a browser of its own each time, whatever the route does to its session
        const browser =
          mode === 'real'
            ? browserOf(w, marcus)
            : await new ApiClient(w.server).demoSignIn('priya');
        const person = mode === 'real' ? marcus : 'priya';
        const reply = await send(browser, method, path, {});
        expect(reply.headers.get(USER_HEADER), `${what}: ${reply.status}`).toBe(person);
        if (mode === 'real') {
          const nobody = await send(new ApiClient(w.server), method, path, {});
          expect(
            nobody.headers.get(USER_HEADER),
            `${what}, signed out: ${nobody.status}`,
          ).toBeNull();
        }
      }
    });

  it('to a sign-in names the new person, and to a sign-out nobody', async () => {
    const w = worlds.real;
    const browser = browserOf(w, marcus);
    const signedIn = await browser.call('POST', '/auth/sign-in', {
      json: { email: 'elena@example.com', password: PASSWORD },
    });
    expect(signedIn.status).toBe(200);
    expect(signedIn.headers.get(USER_HEADER)).toBe(elena);
    expect((await browser.call('GET', '/me')).headers.get(USER_HEADER)).toBe(elena);
    const signedOut = await browser.call('POST', '/auth/sign-out', { json: {} });
    expect(signedOut.status).toBeLessThan(300);
    expect(signedOut.headers.get(USER_HEADER)).toBeNull();
  });
});
