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
import { readFileSync } from 'node:fs';
import { readdir } from 'node:fs/promises';
import { resolve } from 'node:path';
import { afterAll, afterEach, beforeAll, describe, expect, it, vi } from 'vitest';
import { apiRoutes } from '../../src/server/api/index';
import { createAccount } from '../../src/server/auth/accounts';
import { createInvitation } from '../../src/server/auth/invitations';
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
  PATIENT_TEST_MS,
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
    if (demo)
      addPeople(s, [
        ['priya', 'Priya', 'Analyst'],
        ['omar', 'Omar', 'Associate'],
      ]);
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
}, PATIENT_TEST_MS);

afterAll(async () => {
  for (const { s, server } of Object.values(worlds)) {
    await server.close();
    await s.close();
  }
}, PATIENT_TEST_MS);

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
/**
 * Every table, as it is now: what a refused request must leave alone. The
 * sessions and tokens too: a refused request is not a sign that the session
 * or the token was used (review 7, minor 3).
 */
function snapshot(s: TestServices): string {
  const sql = (s.db as unknown as { sql: Sql }).sql;
  return JSON.stringify(
    sql
      .all<{ name: string }>("SELECT name FROM sqlite_master WHERE type = 'table'")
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
    // refused before it is ever used: the refusal does not count as its use
    const before = snapshot(w.s);
    refusedAsAnother(
      await script.call('GET', '/me', { headers: { [ACTING_AS_HEADER]: elena } }),
      'a token',
    );
    expect(snapshot(w.s), 'a token refused').toBe(before);
    const own = await script.call('GET', '/me', { headers: { [ACTING_AS_HEADER]: marcus } });
    expect(own.status).toBe(200);
    expect(own.headers.get(USER_HEADER)).toBe(marcus);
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

/**
 * Answers under /api made outside a route's guard, found by reading the
 * server's entry points (app.ts, api/index.ts, api/route.ts's mountRoutes):
 *  - the router's own 404, for a path with no route and for a method a path
 *    does not take (the server sends no 405);
 *  - the router's errors before a route runs (a broken %-escape in the path);
 *  - and, inside a route after its guard: a body that is not JSON, a body over
 *    the limit, a crash turned into a 500. The rate limits run after the guard
 *    too (mountRoutes), as these do.
 * Not here: hostCheck's 421 for a Host the server does not answer to
 * (http/hardening.ts), which reads no session for a site it is not, and the
 * probes, which are not under /api.
 */
const OUTSIDE: Array<{ what: string; method: string; url: string; body?: string; crash?: true }> = [
  { what: 'a path with no route', method: 'GET', url: '/no-such-route' },
  { what: 'a method the path does not take', method: 'PUT', url: '/me' },
  { what: 'a broken %-escape', method: 'GET', url: '/files/%E0%A4%A' },
  { what: 'a body that is not JSON', method: 'POST', url: '/me/tokens', body: '{not json' },
  {
    what: 'a body over the limit',
    method: 'POST',
    url: '/me/tokens',
    body: JSON.stringify({ name: 'x'.repeat(6 * 1024 * 1024) }),
  },
  {
    what: 'a crash turned into a 500',
    method: 'GET',
    url: '/me/notifications/unread-count',
    crash: true,
  },
];

describe('an answer made outside a route, to a signed-in browser', () => {
  afterEach(() => vi.restoreAllMocks());

  it.each(OUTSIDE)(
    '$what: names who it was for, and refuses a tab acting as another',
    async (o) => {
      const w = worlds.real;
      if (o.crash)
        vi.spyOn(w.s.db.notifications, 'countUnread').mockImplementation(() => {
          throw new TypeError('a bug');
        });
      const browser = browserOf(w, marcus);
      const ask = (headers: Record<string, string>) =>
        browser.call(o.method, o.url, {
          headers: { ...headers, ...(o.body ? { 'content-type': 'application/json' } : {}) },
          ...(o.body ? { form: o.body } : {}),
        });
      const answer = await ask({});
      expect(answer.status, JSON.stringify(answer.json)).toBeGreaterThanOrEqual(400);
      expect((answer.json as { code?: string }).code).not.toBe('signed_in_as_another');
      expect(answer.headers.get(USER_HEADER), o.what).toBe(marcus);
      const before = snapshot(w.s);
      refusedAsAnother(await ask({ [ACTING_AS_HEADER]: elena }), o.what);
      expect(snapshot(w.s), o.what).toBe(before);
    },
  );
});

// ---- answers made for the person who asks: a plain link must not work

/**
 * A download, an export or an evidence pack is made for the person who asks:
 * a copy stamped "downloaded by", an evidence pack "generated by", an export
 * written to the audit trail as theirs. A plain link carries the cookie and no
 * `Countersign-Acting-As`, so from a tab still showing someone who signed out
 * it would be made for whoever is signed in now. So a browser session must
 * say who its tab shows to get one: 428 `acting_as_required` without it,
 * nothing written. A token is unaffected.
 *
 * Which routes: found from the answers, not listed here. Every GET route of
 * the router is asked, with the header, by Quentin in a world where he made
 * nothing; an answer that is not JSON, that carries Content-Disposition, that
 * names him, or that leaves a row naming him, is made for the one who asks.
 * A GET that cannot be answered here, or that names him for another reason,
 * is named below with why, so a new route is decided on the day it is added.
 */
const NAMES_THEM_AS_SUCH: Record<string, string> = {
  'GET /me': 'who is signed in: what a tab asks to learn who it shows',
  'GET /people': 'everyone, him among them',
  'GET /admin/users': 'the accounts, his among them',
  'GET /workspaces/:id/members': 'the members, him among them',
  'GET /bootstrap': 'what the app starts with: the people, him among them',
  'GET /admin/workspaces': 'the workspaces and their owners, him among them',
  'GET /admin/audit': 'the audit log, his own acts among them',
};
const NOT_ANSWERED_HERE: Record<string, string> = {
  // the request here has no conflicts; one conflict whole names no one (answer-bounds.test.ts)
  'GET /change-requests/:id/conflicts/:conflictId': 'a conflict, of a request that has none here',
  // asked by a list's name; its entries are the pack's own lists, without `generatedBy`
  'GET /change-requests/:id/evidence/list': 'a list of the evidence pack, asked for by name',
};

interface Asker {
  s: TestServices;
  server: TestServer;
  /** the one who asks, and whatever names him */
  id: string;
  name: string;
  browser: () => ApiClient;
  token: string;
  fill: (path: string) => string | null;
  gets: string[];
}

const askers: Record<'real' | 'demo', Asker> = {} as never;

const isRow = (row: unknown, id: string, name: string): boolean => {
  const text = JSON.stringify(row);
  return text.includes(`"${id}"`) || text.includes(name);
};

/** Rows naming him, apart from his account and his sessions (marked used once let through). */
function rowsNaming(a: Asker): string {
  const sql = (a.s.db as unknown as { sql: Sql }).sql;
  return JSON.stringify(
    sql
      .all<{ name: string }>("SELECT name FROM sqlite_master WHERE type = 'table'")
      .filter(({ name }) => !['users', 'sessions', 'api_tokens'].includes(name))
      .map(({ name }) => [
        name,
        sql.all(`SELECT * FROM "${name}"`).filter((row) => isRow(row, a.id, a.name)),
      ]),
  );
}

function gets(s: TestServices): string[] {
  return apiRoutes({ ...s, examplesDir: 'examples', maxUploadBytes: 1, version: '0' })
    .filter((r) => r.endpoint.method === 'GET')
    .map((r) => r.endpoint.path);
}

beforeAll(async () => {
  const LEASE = readFileSync(resolve('examples', 'Office Lease - as sent to tenant.docx'));
  // a real instance: Vera made everything; Quentin, an administrator and an owner, made nothing
  {
    const s = openTestServices();
    const server = await startTestServer(s);
    const { wf } = s;
    const vera = await createAccount(s.identity, {
      name: 'Vera Maker',
      email: 'vera@example.com',
      role: 'member',
      password: PASSWORD,
    });
    const name = 'Quentin Asker';
    const id = await createAccount(s.identity, {
      name,
      email: 'quentin@example.com',
      role: 'admin',
      password: PASSWORD,
    });
    const ws = wf.createWorkspace('Deals', '', { members: { [vera]: 'owner', [id]: 'owner' } });
    const book = await wf.addFile(ws.id, 'Book.xlsx', await makeXlsx({ S: [[1, 2]] }), vera);
    const draft = wf.startDraft(book.id, 'd', vera);
    const version = await wf.addDraftVersion(
      draft.id,
      await makeXlsx({ S: [[1, 3]] }),
      'v',
      vera,
      'upload',
      'x.xlsx',
    );
    const cr = await wf.openChangeRequest(draft.id, 'r', '', [], vera);
    const comment = await wf.addComment(cr.id, 'c', null, null, vera);
    const output = await wf.addKeyOutput(book.id, { label: 'B', sheet: 'S', r: 0, c: 1 }, vera);
    const lease = await wf.addFile(ws.id, 'Lease.docx', LEASE, vera);
    const docDraft = wf.startDraft(lease.id, 'w', vera);
    await wf.editDocDraft(docDraft.id, [{ index: 0, text: 'Reworded' }], 'v', vera);
    const docCr = await wf.openChangeRequest(docDraft.id, 'wording', '', [], vera);
    const invitation = createInvitation(
      s.identity,
      vera,
      ws.id,
      { email: 'nia@example.com', role: 'viewer' },
      'http://x',
    ).invitation;
    const webhook = s.db.webhooks.insert({
      workspaceId: ws.id,
      url: 'https://hooks.example.com/hook',
      description: 'h',
      events: '["file.created"]',
      active: true,
      secret: 'sealed',
      createdBy: vera,
    });
    const now = Date.now();
    const key = 'quentins-kept-answer-key';
    s.db.idempotency.begin(id, key, 'h', now, now + 3.6e6);
    s.db.idempotency.finish(
      { userId: id, key, hash: 'h', now, expiresAt: now + 3.6e6, workspaceId: ws.id },
      200,
      JSON.stringify({ ok: true }),
    );
    const ids: Record<string, number> = {
      workspaces: ws.id,
      files: book.id,
      drafts: draft.id,
      versions: version.id,
      comments: comment.id,
      'key-outputs': output.id,
      invitations: invitation.id,
      webhooks: webhook,
      'webhook-deliveries': s.db.deliveries.queue({ webhookId: webhook, event: 'ping' }),
    };
    const fill = (route: string): string | null => {
      const thing = /^\/([\w-]+)\//.exec(route)?.[1] ?? '';
      let unfilled = false;
      const filled = route.replace(/:(\w+)/g, (_, param: string) => {
        // the redline is of a document's request
        if (thing === 'change-requests' && param === 'id')
          return String(route.endsWith('/redline') ? docCr.id : cr.id);
        if (param === 'id' && ids[thing]) return String(ids[thing]);
        if (param === 'vid' || param === 'a') return String(wf.file(book.id).mainVersionId);
        if (param === 'b') return String(version.id);
        if (param === 'userId') return vera;
        if (param === 'key') return key;
        unfilled = true;
        return '';
      });
      // a cell to ask about
      if (unfilled) return null;
      if (route.endsWith('/blame')) return `${filled}?sheet=S&r=1&c=2`;
      if (route.endsWith('/cell-text')) return `${filled}?sheet=S&row=1&col=2`;
      // a search of a sheet
      if (route.endsWith('/find')) return `${filled}?sheet=S&q=1`;
      return route.endsWith('/trace/:b') ? `${filled}?side=new&sheet=S&r=1&c=2` : filled;
    };
    const made = new ApiClient(server);
    made.cookie = `${sessionCookieName(false)}=${startSession(s.identity, id, CLIENT).token}`;
    const token = (await made.call('POST', '/me/tokens', {
      json: { name: 'Nightly', scope: 'read', expiresAt: null },
      headers: { [ACTING_AS_HEADER]: id },
    })) as Reply;
    askers.real = {
      s,
      server,
      id,
      name,
      browser: () => {
        const client = new ApiClient(server);
        client.cookie = `${sessionCookieName(false)}=${startSession(s.identity, id, CLIENT).token}`;
        return client;
      },
      token: (token.json as { secret: string }).secret,
      fill,
      gets: gets(s),
    };
  }
  // the demo: its own routes only, asked by a sample person who made nothing
  {
    const s = openTestServices({ demo: true });
    addPeople(s, [
      ['vera', 'Vera Maker', 'Owner'],
      ['quentin', 'Quentin Asker', 'Analyst'],
    ]);
    const server = await startTestServer(s, { examplesDir: resolve('examples') });
    const sampleFiles = await readdir(resolve('examples'));
    // the one the sample edit knows the layout of
    const sampleBook = 'Harbor Way Model - as sent.xlsx';
    if (!sampleFiles.includes(sampleBook)) throw new Error('The sample file is gone');
    const ws = s.wf.createWorkspace('Samples', '', {
      members: { vera: 'owner', quentin: 'viewer' },
    });
    const file = await s.wf.addFile(
      ws.id,
      sampleBook,
      readFileSync(resolve('examples', sampleBook)),
      'vera',
    );
    const draft = s.wf.startDraft(file.id, 'sample', 'vera');
    const realGets = new Set(gets(askers.real.s));
    askers.demo = {
      s,
      server,
      id: 'quentin',
      name: 'Quentin Asker',
      browser: () => {
        const client = new ApiClient(server);
        client.cookie = `${sessionCookieName(false)}=${startSession(s.identity, 'quentin', CLIENT).token}`;
        return client;
      },
      token: '',
      fill: (route) =>
        route.replace(':name', encodeURIComponent(sampleBook)).replace(':id', String(draft.id)),
      gets: gets(s).filter((route) => !realGets.has(route)),
    };
  }
}, PATIENT_TEST_MS);

afterAll(async () => {
  for (const { s, server } of Object.values(askers)) {
    await server.close();
    await s.close();
  }
}, PATIENT_TEST_MS);

/** Each GET answered with the header, and whether it was made for the one who asks. */
async function madeForTheAsker(a: Asker): Promise<{ found: string[]; problems: string[] }> {
  const found: string[] = [];
  const problems: string[] = [];
  for (const route of a.gets) {
    const key = `GET ${route}`;
    const url = a.fill(route);
    if (url === null) {
      if (!NOT_ANSWERED_HERE[key]) problems.push(`${key}: cannot be filled here`);
      continue;
    }
    const before = rowsNaming(a);
    const reply = await a.browser().call('GET', url, { headers: { [ACTING_AS_HEADER]: a.id } });
    if (reply.status >= 300) {
      if (!NOT_ANSWERED_HERE[key])
        problems.push(`${key}: ${reply.status} ${JSON.stringify(reply.json)}`);
      continue;
    }
    const why = [
      reply.json === undefined && 'a file',
      reply.headers.get('content-disposition') && 'Content-Disposition',
      reply.json !== undefined && isRow(reply.json, a.id, a.name) && 'names him',
      rowsNaming(a) !== before && 'leaves a row naming him',
    ].filter(Boolean);
    if (why.length === 0 || (why.join() === 'names him' && NAMES_THEM_AS_SUCH[key])) continue;
    found.push(`${key} (${why.join(', ')})`);
  }
  return { found, problems };
}

describe('an answer made for the person who asks (a download, an export, an evidence pack)', () => {
  for (const mode of ['real', 'demo'] as const)
    it(`needs a browser to say who its tab shows, and writes nothing without it (${mode})`, async () => {
      const a = askers[mode];
      const { found, problems } = await madeForTheAsker(a);
      expect(problems).toEqual([]);
      expect(found.length, 'routes made for the one who asks').toBeGreaterThan(0);
      const wrong: string[] = [];
      for (const entry of found) {
        const route = entry.slice(4, entry.indexOf(' ('));
        const url = a.fill(route) ?? '';
        const browser = a.browser();
        const before = snapshot(a.s);
        const plain = await browser.call('GET', url);
        const code = (plain.json as { code?: string } | undefined)?.code;
        if (plain.status !== 428 || code !== 'acting_as_required')
          wrong.push(`${entry}: answered ${plain.status} ${code ?? ''} without the header`);
        else if (plain.headers.get('content-disposition'))
          wrong.push(`${entry}: refused as a download`);
        if (snapshot(a.s) !== before) wrong.push(`${entry}: wrote something without the header`);
        if (a.token) {
          // a script with a token says who it is by the token
          const script = new ApiClient(a.server, { authorization: `Bearer ${a.token}` });
          const byToken = await script.call('GET', url);
          if ((byToken.json as { code?: string } | undefined)?.code === 'acting_as_required')
            wrong.push(`${entry}: refused to a token`);
        }
      }
      // and nothing else is refused for want of the header
      const pinned = new Set(found.map((entry) => entry.slice(4, entry.indexOf(' ('))));
      for (const route of a.gets.filter((r) => !pinned.has(r))) {
        const url = a.fill(route);
        if (url === null) continue;
        const plain = await a.browser().call('GET', url);
        if ((plain.json as { code?: string } | undefined)?.code === 'acting_as_required')
          wrong.push(`GET ${route}: refused, though nothing in it is made for the one who asks`);
      }
      expect(wrong).toEqual([]);
      console.info(`made for the one who asks (${mode}):\n  ${found.join('\n  ')}`);
    });
});

describe('a HEAD request', () => {
  for (const mode of ['real', 'demo'] as const)
    it(`is refused with 405 and the methods allowed, on every GET of the router, writing nothing (${mode})`, async () => {
      // the app never sends HEAD; Express would answer one with the GET route, which may write
      // (an audit export recorded that nobody received: review 8, minor 1). It is not an unknown
      // route either (review 9): 405, with Allow naming GET
      const a = askers[mode];
      const wrong: string[] = [];
      for (const route of a.gets) {
        const url = a.fill(route);
        if (url === null) continue;
        for (const headers of [{ [ACTING_AS_HEADER]: a.id }, { [ACTING_AS_HEADER]: '' }]) {
          const browser = a.browser();
          // a session last seen elsewhere: any use of it would be written
          (a.s.db as unknown as { sql: { run(sql: string, ...v: unknown[]): void } }).sql.run(
            "UPDATE sessions SET address = '10.9.9.9'",
          );
          const before = snapshot(a.s);
          const reply = await browser.call('HEAD', url, { headers });
          const what = `HEAD ${route}${headers[ACTING_AS_HEADER] ? ' (header)' : ''}`;
          if (reply.status !== 405) wrong.push(`${what}: ${reply.status}`);
          const allow = (reply.headers.get('allow') ?? '').split(/,\s*/);
          if (!allow.includes('GET') || allow.includes('HEAD'))
            wrong.push(`${what}: Allow ${reply.headers.get('allow')}`);
          if (reply.bytes.length) wrong.push(`${what}: a body`);
          if (reply.headers.get(USER_HEADER) !== a.id) wrong.push(`${what}: does not name him`);
          if (reply.headers.get('content-disposition')) wrong.push(`${what}: a download`);
          if (snapshot(a.s) !== before) wrong.push(`${what}: wrote something`);
        }
      }
      // a path no route has is still unknown
      const unknown = await a.browser().call('HEAD', '/no-such-thing');
      expect(unknown.status).toBe(404);
      expect(wrong).toEqual([]);
    });
});

/** Who the browser is signed in as now. */
const whoFor = async (browser: ApiClient): Promise<string | null> =>
  (await browser.call('GET', '/me', { headers: { [ACTING_AS_HEADER]: '' } })).headers.get(
    USER_HEADER,
  );

/** A browser in the demo that was Priya, then switched to Omar: its tabs may show either. */
async function switched(): Promise<ApiClient> {
  const w = worlds.demo;
  const browser = await new ApiClient(w.server).demoSignIn('priya');
  await browser.call('POST', '/demo/sign-in', {
    json: { userId: 'omar' },
    headers: { [ACTING_AS_HEADER]: 'priya' },
  });
  expect(await whoFor(browser)).toBe('omar');
  return browser;
}

describe('the demo’s person switch', () => {
  it('refuses an old tab, on every route of the demo, writing nothing', async () => {
    const w = worlds.demo;
    const browser = await switched();
    const before = snapshot(w.s);
    for (const { method, path } of w.routes)
      refusedAsAnother(
        await send(browser, method, path, { [ACTING_AS_HEADER]: 'priya' }),
        `${method} ${path}`,
      );
    expect(snapshot(w.s)).toBe(before);
    // the tab showing who is signed in now goes on
    const me = await browser.call('GET', '/me', { headers: { [ACTING_AS_HEADER]: 'omar' } });
    expect(me.status).toBe(200);
    expect(me.headers.get(USER_HEADER)).toBe('omar');
  });

  it('refuses an old tab’s switch too: it must reload to see who it is now', async () => {
    const browser = await switched();
    const back = await browser.call('POST', '/demo/sign-in', {
      json: { userId: 'priya' },
      headers: { [ACTING_AS_HEADER]: 'priya' },
    });
    refusedAsAnother(back, 'POST /demo/sign-in from the old tab');
    expect(await whoFor(browser), 'still Omar').toBe('omar');
  });

  it('holds without a session: the visitor is the first sample person, and a tab showing another is refused', async () => {
    const w = worlds.demo;
    const visitor = new ApiClient(w.server);
    const first = (
      await visitor.call('GET', '/me', { headers: { [ACTING_AS_HEADER]: '' } })
    ).headers.get(USER_HEADER);
    expect(first).toBeTruthy();
    const other = first === 'omar' ? 'priya' : 'omar';
    const before = snapshot(w.s);
    for (const { method, path } of w.routes.filter((r) => r.path !== '/demo/sign-in'))
      refusedAsAnother(
        await send(new ApiClient(w.server), method, path, { [ACTING_AS_HEADER]: other }),
        `${method} ${path}`,
      );
    expect(snapshot(w.s)).toBe(before);
  });

  it('a write in flight when the person switches is not made as the new person, and not at all', async () => {
    const w = worlds.demo;
    const { wf } = w.s;
    const ws = wf.createWorkspace('Switching', '', {
      members: { priya: 'owner', omar: 'owner' },
    }).id;
    const file = await wf.addFile(ws, 'Book.xlsx', await makeXlsx({ S: [[1, 2]] }), 'priya');
    const draft = wf.startDraft(file.id, 'Priya’s', 'priya');
    const browser = await new ApiClient(w.server).demoSignIn('priya');
    const otherTab = new ApiClient(w.server);
    // held while the engine works on the save
    let release!: () => void;
    const released = new Promise<void>((done) => (release = done));
    let reached!: () => void;
    const atTheEngine = new Promise<void>((done) => (reached = done));
    const run = w.s.engine.run.bind(w.s.engine);
    const held = vi.spyOn(w.s.engine, 'run').mockImplementation((async (
      name: string,
      args: unknown,
    ) => {
      reached();
      await released;
      return run(name as never, args as never);
    }) as typeof w.s.engine.run);
    const versions = w.s.db.versions.countInDraft(draft.id);
    const saving = browser.call('POST', `/drafts/${draft.id}/edits`, {
      json: {
        edits: [{ kind: 'set', sheet: 'S', addr: 'A1', input: '9' }],
        message: 'm',
        headVersionId: wf.draft(draft.id).headVersionId,
      },
      headers: { [ACTING_AS_HEADER]: 'priya' },
    });
    await atTheEngine;
    held.mockRestore();
    // another tab of the same browser switches to Omar meanwhile
    otherTab.cookie = browser.cookie;
    const switching = await otherTab.call('POST', '/demo/sign-in', {
      json: { userId: 'omar' },
      headers: { [ACTING_AS_HEADER]: 'priya' },
    });
    expect(switching.status).toBe(200);
    release();
    const saved = await saving;
    // the session the save came with is gone: refused, nothing written, as no one
    expect(saved.status, JSON.stringify(saved.json)).toBe(401);
    expect(w.s.db.versions.countInDraft(draft.id)).toBe(versions);
    expect(wf.draft(draft.id).headVersionId).toBe(draft.headVersionId);
  });
});
