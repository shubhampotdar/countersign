/**
 * A route that waits (a password hashed, the engine working, a file stored)
 * and then writes relies on what it read before the wait. Whatever it read
 * and relies on is checked again inside its final write, or the write is
 * refused: "act on what was shown", applied to the server's own waits.
 *
 * The routes come from the router: every route declared as settling its write
 * waits on work first (route.ts), and each must have a row here naming what
 * it reads before its wait. For each thing named, a request is held at its
 * last wait, after the slow work and before the write; the thing changes; the
 * request goes on. It must be refused, and write nothing.
 */
import { readFileSync } from 'node:fs';
import path from 'node:path';
import type * as Dns from 'node:dns/promises';
import { afterEach, describe, expect, it, vi } from 'vitest';
import { applyEdits } from '../../src/engine/xlsx/write';
import { apiRoutes } from '../../src/server/api/index';
import {
  completePasswordReset,
  createAccount,
  createPasswordReset,
} from '../../src/server/auth/accounts';
import { Passwords } from '../../src/server/auth/passwords';
import { DiskBlobStore } from '../../src/server/blobs/disk-blob-store';
import { InlineWork } from '../../src/server/work/inline';
import { currentRequest } from '../../src/server/work/request-context';
import { Results } from '../../src/server/workflow/results';
import { makeXlsx } from '../helpers';
import {
  ApiClient,
  openTestServices,
  type Reply,
  shown,
  startTestServer,
  type TestServer,
  type TestServices,
  PATIENT_TEST_MS,
} from './harness';

const PASSWORD = 'a long password';
const LEASE = readFileSync(path.resolve('examples', 'Office Lease - as sent to tenant.docx'));

/** Every route declared as waiting on work before its write, outside the demo and in it. */
const WAITING = new Set<string>();
for (const demo of [false, true]) {
  const s = openTestServices({ demo });
  for (const r of apiRoutes({ ...s, examplesDir: 'examples', maxUploadBytes: 1, version: '0' }))
    if (r.writes === 'settles') WAITING.add(`${r.endpoint.method} ${r.endpoint.path}`);
  await s.close();
}

// ---- holding a request at its last wait

/** Counts the waits of the request being sent, and holds it at one of them. */
const { hold, waited } = vi.hoisted(() => {
  const held = {
    active: false,
    count: 0,
    at: 0,
    /** whether the waiting request is the one being sent: not one a change makes */
    mine: (): boolean => false,
    reached: (): void => undefined,
    released: Promise.resolve(),
  };
  /** One wait of the request done: held here when its turn comes. */
  async function oneWait(): Promise<void> {
    if (!held.active || !held.mine()) return;
    held.count++;
    if (held.count === held.at) {
      held.reached();
      await held.released;
    }
  }
  return { hold: held, waited: oneWait };
});

// a webhook's address is looked up before it is stored: names under .test are this machine
vi.mock('node:dns/promises', async (original) => {
  const real = await original<typeof Dns>();
  const lookup = async (host: string, options: unknown) => {
    if (!host.endsWith('.test')) return real.lookup(host, options as never);
    await waited();
    return [{ address: '127.0.0.1', family: 4 }];
  };
  return { ...real, default: { ...real, lookup }, lookup };
});

/** A request that has not started its final write. */
hold.mine = (): boolean => {
  const request = currentRequest();
  return request !== undefined && !request.writing;
};

/** Wrap an async method so each call by the request is a wait, held when its turn comes. */
function waitsAt<T extends object>(proto: T, name: keyof T & string): void {
  const original = proto[name] as (...args: unknown[]) => Promise<unknown>;
  (proto as Record<string, unknown>)[name] = async function (this: unknown, ...args: unknown[]) {
    const out = await original.apply(this, args);
    await waited();
    return out;
  };
}
waitsAt(Passwords.prototype, 'hash');
waitsAt(Passwords.prototype, 'verify');
waitsAt(Results.prototype, 'of');
waitsAt(InlineWork.prototype, 'run');
waitsAt(DiskBlobStore.prototype, 'put');
waitsAt(DiskBlobStore.prototype, 'get');
waitsAt(DiskBlobStore.prototype, 'stage');
waitsAt(DiskBlobStore.prototype, 'adopt');

// ---- the world a request is sent in

interface World {
  s: TestServices;
  server: TestServer;
  ana: ApiClient;
  anaId: string;
  vpId: string;
  guest: ApiClient;
  ws: number;
  book: number;
  lease: number;
  /** a draft of the workbook with a change request, approved, behind a Main that moved */
  draft: number;
  cr: number;
  /** a draft of the workbook without a change request */
  loose: number;
  docDraft: number;
  resetToken: string;
  invitation: { id: number; token: string };
  webhook: number;
  /** a placed copy, to draft from */
  placed: { token: string; versionId: number };
  returned: Buffer;
}

let open: World[] = [];
afterEach(async () => {
  for (const w of open) {
    await w.server.close();
    await w.s.close();
  }
  open = [];
}, PATIENT_TEST_MS);

const tokenOf = (link: string): string =>
  link
    .slice(link.lastIndexOf('#') + 1)
    .split('=')
    .at(-1) ?? '';

async function signedIn(server: TestServer, email: string): Promise<ApiClient> {
  const client = new ApiClient(server);
  const reply = await client.call('POST', '/auth/sign-in', { json: { email, password: PASSWORD } });
  if (reply.status !== 200) throw new Error(`sign-in ${email}: ${reply.status}`);
  return client;
}

async function world(): Promise<World> {
  const s = openTestServices();
  const server = await startTestServer(s);
  s.webhooks.allowPrivate = true;
  const person = (name: string, email: string) =>
    createAccount(s.identity, { name, email, role: 'member', password: PASSWORD });
  const anaId = await person('Ana', 'ana@example.com');
  const vpId = await person('Vera', 'vp@example.com');
  const ana = await signedIn(server, 'ana@example.com');
  const { wf } = s;
  const ws = wf.createWorkspace('Deals', '', { members: { [anaId]: 'owner', [vpId]: 'owner' } }).id;
  const bytes = await makeXlsx({ S: [[1, 2, 3]] });
  const book = (await wf.addFile(ws, 'Book.xlsx', bytes, anaId)).id;
  const lease = (await wf.addFile(ws, 'Lease.docx', LEASE, anaId)).id;
  const crs = [];
  for (const [addr, input] of [
    ['A1', '10'],
    ['B1', '20'],
  ]) {
    const d = wf.startDraft(book, addr, anaId);
    await wf.editDraft(d.id, [{ kind: 'set', sheet: 'S', addr, input }], addr, anaId);
    const cr = await wf.openChangeRequest(d.id, addr, '', [vpId], anaId);
    wf.review(cr.id, 'approved', '', vpId, wf.draft(cr.draftId).headVersionId);
    crs.push(cr);
  }
  await wf.merge(crs[0].id, {}, vpId);
  const cr = wf.cr(crs[1].id);
  const loose = wf.startDraft(book, 'Loose', anaId);
  await wf.editDraft(loose.id, [{ kind: 'set', sheet: 'S', addr: 'C1', input: '30' }], 'C', anaId);
  const docDraft = wf.startDraft(lease, 'Wording', anaId).id;
  const resetToken = tokenOf(createPasswordReset(s.identity, anaId, 'http://localhost').link);
  const invited = await ana.call('POST', `/workspaces/${ws}/invitations`, {
    json: { email: 'nia@example.com', role: 'editor' },
  });
  const invitation = {
    id: (invited.json as { invitation: { id: number } }).invitation.id,
    token: tokenOf((invited.json as { link: string }).link),
  };
  const hook = await ana.call('POST', `/workspaces/${ws}/webhooks`, {
    json: { url: 'http://hooks.test:9/hook', events: ['change_request.opened'] },
  });
  const copy = await ana.call('GET', `/versions/${wf.file(book).mainVersionId}/download`);
  const returned = await applyEdits(copy.bytes, [
    { kind: 'set', sheet: 'S', addr: 'C1', input: '99' },
  ]);
  const place = await ana.call('POST', `/files/${book}/place`, {
    form: upload(returned, 'B.xlsx'),
  });
  const w: World = {
    s,
    server,
    ana,
    anaId,
    vpId,
    guest: new ApiClient(server),
    ws,
    book,
    lease,
    draft: cr.draftId,
    cr: cr.id,
    loose: loose.id,
    docDraft,
    resetToken,
    invitation,
    webhook: (hook.json as { webhook: { id: number } }).webhook.id,
    placed: {
      token: (place.json as { token: string }).token,
      versionId: (place.json as { version: { id: number } }).version.id,
    },
    returned,
  };
  open.push(w);
  return w;
}

function upload(bytes: Buffer, name: string, fields: Record<string, string> = {}): FormData {
  const form = new FormData();
  for (const [k, v] of Object.entries(fields)) form.append(k, v);
  form.append('file', new Blob([new Uint8Array(bytes)]), name);
  return form;
}

// ---- what each waiting route reads before its wait, and how that changes

interface Read {
  what: string;
  change(w: World): void | Promise<void>;
}

/** The person signed in elsewhere, or a reset, ends this session. */
const SESSION: Read = {
  what: 'the session it came with',
  change: (w) => void w.s.db.sessions.deleteAllOf(w.anaId, null),
};
/** Someone removed them from the workspace. */
const MEMBERSHIP: Read = {
  what: 'their membership of the workspace',
  change: (w) => void w.s.db.members.remove(w.ws, w.anaId),
};
/** An owner made them a viewer. */
const ROLE: Read = {
  what: 'their role',
  change: (w) => w.s.db.members.put(w.ws, w.anaId, 'viewer'),
};
const SIGNED_IN = [SESSION, MEMBERSHIP, ROLE];

/** Another version saved to a draft. */
const headMoves = (draft: (w: World) => number): Read => ({
  what: "the draft's newest version",
  change: async (w) => {
    await w.s.wf.editDraft(
      draft(w),
      [{ kind: 'set', sheet: 'S', addr: 'D1', input: '7' }],
      'Meanwhile',
      w.anaId,
    );
  },
});

interface Row {
  send(w: World): Promise<Reply>;
  reads: Read[];
  /** why a route declared as settling has no wait before its write (its awaits follow the commit) */
  noWaitBefore?: string;
}

const ROWS: Record<string, Row> = {
  'POST /auth/setup': {
    send: (w) =>
      w.guest.call('POST', '/auth/setup', {
        json: { name: 'Sam', email: 'sam@example.com', password: PASSWORD },
      }),
    reads: [
      {
        what: 'that nobody has set it up',
        change: (w) => {
          w.s.db.users.insertAccount({
            id: 'first-admin',
            name: 'First',
            title: '',
            team: '',
            initials: 'F',
            color: '#000',
            email: 'first@example.com',
            role: 'admin',
            passwordHash: null,
          });
        },
      },
    ],
  },
  'POST /auth/sign-in': {
    send: (w) =>
      w.guest.call('POST', '/auth/sign-in', {
        json: { email: 'ana@example.com', password: PASSWORD },
      }),
    reads: [
      {
        what: 'the password it was checked against (a reset completes)',
        change: async (w) => {
          const token = tokenOf(createPasswordReset(w.s.identity, w.anaId, 'http://x').link);
          await completePasswordReset(
            w.s.identity,
            { token, password: 'a brand new password' },
            { address: '127.0.0.1', device: 'test' },
          );
        },
      },
    ],
  },
  'POST /me/password': {
    send: (w) =>
      w.ana.call('POST', '/me/password', {
        json: { currentPassword: PASSWORD, newPassword: 'another long password' },
      }),
    reads: [
      SESSION,
      {
        what: 'the current password it was checked against',
        change: (w) => w.s.db.users.setPasswordHash(w.anaId, 'changed-elsewhere'),
      },
    ],
  },
  'POST /auth/password-reset/complete': {
    send: (w) =>
      w.guest.call('POST', '/auth/password-reset/complete', {
        json: { token: w.resetToken, password: 'a brand new password' },
      }),
    reads: [
      {
        what: 'the reset link (withdrawn)',
        change: (w) => void w.s.db.passwordResets.deleteAllOf(w.anaId),
      },
    ],
  },
  'POST /invitations/accept': {
    send: (w) =>
      w.guest.call('POST', '/invitations/accept', {
        json: { token: w.invitation.token, name: 'Nia', password: PASSWORD },
      }),
    reads: [
      {
        what: 'the invitation (withdrawn)',
        change: (w) => void w.s.db.invitations.delete(w.invitation.id),
      },
      {
        what: 'that no account has the address',
        change: async (w) => {
          await createAccount(w.s.identity, {
            name: 'Nia',
            email: 'nia@example.com',
            role: 'member',
            password: null,
          });
        },
      },
    ],
  },
  'POST /workspaces/:id/files': {
    send: async (w) =>
      w.ana.call('POST', `/workspaces/${w.ws}/files`, {
        form: upload(await makeXlsx({ S: [[5]] }), 'New.xlsx'),
      }),
    reads: [
      ...SIGNED_IN,
      {
        what: 'that the name is free',
        change: async (w) => {
          await w.s.wf.addFile(w.ws, 'New.xlsx', await makeXlsx({ S: [[6]] }), w.vpId);
        },
      },
    ],
  },
  'POST /files/:id/key-outputs': {
    send: (w) =>
      w.ana.call('POST', `/files/${w.book}/key-outputs`, {
        json: { sheet: 'S', r: 1, c: 3, label: 'Out' },
      }),
    reads: [...SIGNED_IN],
  },
  'POST /files/:id/place': {
    send: (w) =>
      w.ana.call('POST', `/files/${w.book}/place`, { form: upload(w.returned, 'Back.xlsx') }),
    reads: [...SIGNED_IN],
  },
  'POST /files/:id/place/draft': {
    send: (w) =>
      w.ana.call('POST', `/files/${w.book}/place/draft`, {
        json: { ...w.placed, originalName: 'Back.xlsx' },
      }),
    reads: [
      ...SIGNED_IN,
      {
        what: 'the placed copy (drafted from already)',
        change: async (w) => {
          await w.s.wf.draftFromCopy(
            w.book,
            w.placed.token,
            w.placed.versionId,
            'Returned',
            'From the copy',
            'B.xlsx',
            w.anaId,
          );
        },
      },
    ],
  },
  'POST /drafts/:id/versions': {
    send: async (w) =>
      w.ana.call('POST', `/drafts/${w.loose}/versions`, {
        form: upload(await makeXlsx({ S: [[1, 2, 4]] }), 'Book.xlsx', {
          headVersionId: String(w.s.wf.draft(w.loose).headVersionId),
        }),
      }),
    reads: [...SIGNED_IN, headMoves((w) => w.loose)],
  },
  'POST /drafts/:id/edits': {
    send: (w) =>
      w.ana.call('POST', `/drafts/${w.loose}/edits`, {
        json: {
          edits: [{ kind: 'set', sheet: 'S', addr: 'E1', input: '1' }],
          headVersionId: w.s.wf.draft(w.loose).headVersionId,
        },
      }),
    reads: [...SIGNED_IN, headMoves((w) => w.loose)],
  },
  // edits made on the version the draft started from, put on its newest: a merge, then the write
  'POST /drafts/:id/rebase': {
    send: (w) =>
      w.ana.call('POST', `/drafts/${w.loose}/rebase`, {
        json: {
          editedOn: w.s.wf.draft(w.loose).baseVersionId,
          onto: w.s.wf.draft(w.loose).headVersionId,
          edits: [{ kind: 'set', sheet: 'S', addr: 'E1', input: '1' }],
        },
      }),
    reads: [...SIGNED_IN, headMoves((w) => w.loose)],
  },
  'POST /drafts/:id/doc-edits': {
    send: (w) =>
      w.ana.call('POST', `/drafts/${w.docDraft}/doc-edits`, {
        json: {
          blocks: [{ index: 1, text: 'A new second paragraph.' }],
          headVersionId: w.s.wf.draft(w.docDraft).headVersionId,
        },
      }),
    reads: [
      ...SIGNED_IN,
      {
        what: "the draft's newest version",
        change: async (w) => {
          await w.s.wf.editDocDraft(
            w.docDraft,
            [{ index: 2, text: 'Meanwhile.' }],
            'Meanwhile',
            w.anaId,
          );
        },
      },
    ],
  },
  'POST /drafts/:id/change-request': {
    send: (w) =>
      w.ana.call('POST', `/drafts/${w.loose}/change-request`, {
        json: { title: 'Loose', reviewers: [w.vpId] },
      }),
    reads: [],
    noWaitBefore: 'its reads and its write are one transaction; the checks start after the commit',
  },
  'POST /change-requests/:id/comments': {
    send: (w) =>
      w.ana.call('POST', `/change-requests/${w.cr}/comments`, {
        json: { body: 'Why?', anchor: { sheet: 'S', r: 1, c: 2 } },
      }),
    reads: [SESSION, MEMBERSHIP],
  },
  'POST /change-requests/:id/rerun-checks': {
    send: (w) => w.ana.call('POST', `/change-requests/${w.cr}/rerun-checks`),
    reads: [...SIGNED_IN, headMoves((w) => w.draft)],
  },
  'POST /change-requests/:id/merge': {
    send: (w) =>
      w.ana.call('POST', `/change-requests/${w.cr}/merge`, {
        json: { resolutions: {}, ...shown.merge(w.s, w.cr) },
      }),
    reads: [
      ...SIGNED_IN,
      headMoves((w) => w.draft),
      {
        what: 'the approval it counted',
        change: (w) => {
          w.s.wf.review(
            w.cr,
            'changes_requested',
            'Wait',
            w.vpId,
            w.s.wf.draft(w.draft).headVersionId,
          );
        },
      },
      {
        what: 'that the request is open',
        change: (w) => void w.s.wf.closeChangeRequest(w.cr, w.vpId),
      },
      {
        what: 'the approvals the workspace requires (raised)',
        change: (w) => void w.s.wf.updateWorkspaceSettings(w.ws, { requiredApprovals: 2 }),
      },
      {
        // the request moves B1 from 2 to 20: past any limit, and Ana has not approved it
        what: 'the impact rule (switched on)',
        change: async (w) => {
          await w.s.wf.addKeyOutput(w.book, { sheet: 'S', r: 0, c: 1, label: 'B' }, w.anaId);
          w.s.wf.updateWorkspaceSettings(w.ws, { impactBps: 50, impactApprover: w.anaId });
        },
      },
    ],
  },
  'POST /change-requests/:id/checks': {
    send: (w) =>
      w.ana.call('POST', `/change-requests/${w.cr}/checks`, {
        json: { name: 'Lender review', status: 'passed', summary: 'Fine' },
      }),
    reads: [SESSION, MEMBERSHIP, headMoves((w) => w.draft)],
  },
  'POST /workspaces/:id/webhooks': {
    send: (w) =>
      w.ana.call('POST', `/workspaces/${w.ws}/webhooks`, {
        json: { url: 'http://hooks.test:9/other', events: ['change_request.opened'] },
      }),
    reads: [...SIGNED_IN],
  },
  'PATCH /webhooks/:id': {
    send: (w) =>
      w.ana.call('PATCH', `/webhooks/${w.webhook}`, {
        json: {
          ...shown.webhook(w.s, w.webhook),
          url: 'http://hooks.test:9/moved',
          description: 'CI',
        },
      }),
    reads: [
      ...SIGNED_IN,
      {
        what: 'the webhook as it was shown (changed by someone else)',
        change: (w) => {
          const hook = w.s.db.webhooks.get(w.webhook);
          if (!hook) throw new Error('The webhook is gone');
          w.s.db.webhooks.update(w.webhook, { ...hook, description: 'Someone else' });
        },
      },
    ],
  },
};

// ---- the database, before and after

/** Written on every request before any route runs: when a session or token was last used. */
const BEFORE_THE_ROUTE: Record<string, readonly string[]> = {
  sessions: ['last_seen_at', 'device', 'address'],
  api_tokens: ['last_used_at'],
};

type Sql = { all<T>(sql: string, ...args: unknown[]): T[] };

function snapshot(w: World): Map<string, string> {
  const sql = (w.s.db as unknown as { sql: Sql }).sql;
  const tables = new Map<string, string>();
  const names = sql.all<{ name: string }>(
    "SELECT name FROM sqlite_master WHERE type = 'table' AND name NOT LIKE 'sqlite_%'",
  );
  for (const { name } of names) {
    const skip = BEFORE_THE_ROUTE[name] ?? [];
    let rows = sql
      .all<Record<string, unknown>>(`SELECT * FROM "${name}"`)
      .map((row) => Object.fromEntries(Object.entries(row).filter(([c]) => !skip.includes(c))));
    // a refusal is on the record: that is not a write
    if (name === 'audit_events')
      rows = rows.filter((r) => !/refused|failed/.test(String(r.action)));
    tables.set(name, JSON.stringify(rows));
  }
  return tables;
}

const changedTables = (a: Map<string, string>, b: Map<string, string>): string[] =>
  [...b.keys()].filter((t) => a.get(t) !== b.get(t));

/** Send `row`'s request, held at its last wait while `read` changes; its answer and what it left. */
async function raced(row: Row, read: Read): Promise<{ reply: Reply; left: string[] }> {
  // how many waits the request makes, on a world of its own
  const dry = await world();
  hold.active = true;
  hold.count = 0;
  hold.at = Number.POSITIVE_INFINITY;
  const first = await row.send(dry).finally(() => (hold.active = false));
  expect(first.status, `sent as it is: ${JSON.stringify(first.json)}`).toBeLessThan(300);
  const waits = hold.count;
  expect(waits, 'the route waits on something').toBeGreaterThan(0);

  const w = await world();
  let reached!: () => void;
  const atTheWait = new Promise<void>((resolve) => (reached = resolve));
  let release!: () => void;
  hold.released = new Promise<void>((resolve) => (release = resolve));
  hold.reached = reached;
  hold.count = 0;
  hold.at = waits;
  hold.active = true;
  const sending = row.send(w);
  await atTheWait;
  hold.active = false;
  await read.change(w);
  const before = snapshot(w);
  release();
  const reply = await sending;
  return { reply, left: changedTables(before, snapshot(w)) };
}

describe('a route that waits, then writes', () => {
  it('has a row naming what it reads before its wait', () => {
    expect([...WAITING].filter((route) => !(route in ROWS))).toEqual([]);
    expect(Object.keys(ROWS).filter((route) => !WAITING.has(route))).toEqual([]);
  });

  for (const [route, row] of Object.entries(ROWS))
    if (row.noWaitBefore)
      it(`${route}: waits on nothing before its write (${row.noWaitBefore})`, async () => {
        const w = await world();
        hold.active = true;
        hold.count = 0;
        hold.at = Number.POSITIVE_INFINITY;
        const reply = await row.send(w).finally(() => (hold.active = false));
        expect(reply.status, JSON.stringify(reply.json)).toBeLessThan(300);
        expect(hold.count).toBe(0);
      });

  for (const [route, row] of Object.entries(ROWS))
    for (const read of row.reads)
      it(`${route}: refuses, and writes nothing, when ${read.what} changes during its wait`, async () => {
        const { reply, left } = await raced(row, read);
        expect(reply.status, JSON.stringify(reply.json)).toBeGreaterThanOrEqual(400);
        expect(reply.status, JSON.stringify(reply.json)).toBeLessThan(500);
        expect(left).toEqual([]);
      });
});

// ---- the merge's recheck of the impact rule, and what it does not refuse

const MERGE_KEY = 'merge-after-a-wait-0001';
const CHANGED_DURING =
  'The impact rule or the key outputs changed while this merge was being prepared. Merge again to apply the rule as it is now.';

/** The merge of `w.cr`, under `MERGE_KEY`, after `prepare` (not part of the request). */
function merging(prepare: (w: World) => void | Promise<void> = () => undefined): Row {
  return {
    send: async (w) => {
      await prepare(w);
      return w.ana.call('POST', `/change-requests/${w.cr}/merge`, {
        json: { resolutions: {}, ...shown.merge(w.s, w.cr) },
        headers: { 'Idempotency-Key': MERGE_KEY },
      });
    },
    reads: [],
  };
}

/** The impact rule on, with Vera (who approved) its approver: the merge passes it. */
const ruleOnApproved = async (w: World): Promise<void> => {
  await w.s.wf.addKeyOutput(w.book, { sheet: 'S', r: 0, c: 1, label: 'B' }, w.anaId);
  w.s.wf.updateWorkspaceSettings(w.ws, { impactBps: 50, impactApprover: w.vpId });
};

const mainVersions = (w: World): number => w.s.db.versions.countOnMain(w.book);

describe('a merge, when the rules are saved during its wait', () => {
  for (const [what, settings] of [
    ['the impact rule saved again with the same values', { impactBps: 50 }],
    ['another rule changed: only owners merge', { onlyOwnersMerge: true }],
    ['another rule changed: stale approvals dismissed', { dismissStaleApprovals: true }],
  ] as const)
    it(`is not refused for ${what}`, async () => {
      const { reply, left } = await raced(merging(ruleOnApproved), {
        what,
        change: (w) =>
          void w.s.wf.updateWorkspaceSettings(w.ws, { impactApprover: w.vpId, ...settings }),
      });
      expect(reply.status, JSON.stringify(reply.json)).toBe(200);
      expect(left).toContain('versions');
    });

  it('is refused in these words when the impact rule changed; asked again, it runs again', async () => {
    const switchedOn: Read = {
      what: 'the impact rule (switched on)',
      change: async (w) => {
        await w.s.wf.addKeyOutput(w.book, { sheet: 'S', r: 0, c: 1, label: 'B' }, w.anaId);
        w.s.wf.updateWorkspaceSettings(w.ws, { impactBps: 50, impactApprover: w.anaId });
      },
    };
    const row = merging();
    const { reply, left } = await raced(row, switchedOn);
    expect(reply.status).toBe(409);
    expect(reply.json).toMatchObject({
      code: 'conflict',
      error: CHANGED_DURING,
      blockers: [CHANGED_DURING],
      reason: 'merge_blocked',
    });
    // held mid-request, the key was reserved; the refusal released it (below: nothing under it)
    expect(left).toEqual(['idempotency_keys']);
    const w = open.at(-1) as World;
    const versions = mainVersions(w);

    // a refusal is not kept: the key is free, and asking again with it runs the merge again,
    // judging the rule as it now stands. It does not apply here (B1 is a number, the rule is for
    // percentages), so the merge lands, once; asked again after that, the success is replayed
    const status = await w.ana.call('GET', `/idempotency/${MERGE_KEY}`);
    expect(status.json).toEqual({ state: 'none' });
    // the request as first sent: the versions it was shown, the same key
    const sameRequest = {
      json: { resolutions: {}, ...shown.merge(w.s, w.cr) },
      headers: { 'Idempotency-Key': MERGE_KEY },
    };
    const resend = () => w.ana.call('POST', `/change-requests/${w.cr}/merge`, sameRequest);
    const again = await resend();
    expect(again.status, JSON.stringify(again.json)).toBe(200);
    expect(again.headers.get('Idempotent-Replay')).toBeNull();
    const replayed = await resend();
    expect(replayed.status).toBe(200);
    expect(replayed.headers.get('Idempotent-Replay')).toBe('true');
    expect(replayed.json).toEqual(again.json);
    expect(mainVersions(w)).toBe(versions + 1);
  });
});
