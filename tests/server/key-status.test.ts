/**
 * `GET /idempotency/:key` answers for the caller's own keys only. Asked about
 * another person's key, it must not tell whether their request happened:
 * the answer is the one a key never sent gets, or an expired one, and so is
 * the work done to give it. A test cannot time a lookup finely enough to
 * matter, so it shows what decides the time: the same statements run, in the
 * same order, and the one that looks the key up searches the primary key
 * (person, key) the same way whether a row for that key exists under another
 * person or nowhere.
 */
import { afterAll, beforeAll, describe, expect, it, vi } from 'vitest';
import { createAccount } from '../../src/server/auth/accounts';
import { Connection } from '../../src/server/db/connection';
import { IDEMPOTENCY_HEADER, IDEMPOTENCY_HOURS } from '../../src/shared/api/common';
import { makeXlsx } from '../helpers';
import {
  ApiClient,
  openTestServices,
  startTestServer,
  type TestServer,
  type TestServices,
  PATIENT_TEST_MS,
} from './harness';

const PASSWORD = 'a long password';
const ANAS_KEY = 'anas-own-key-0000000001';
const NEVER_SENT = 'never-sent-key-000000001';
const EXPIRED = 'bobs-expired-key-0000001';

let s: TestServices;
let server: TestServer;
let ana: ApiClient;
let bob: ApiClient;

async function signedIn(email: string): Promise<ApiClient> {
  const client = new ApiClient(server);
  await client.call('POST', '/auth/sign-in', { json: { email, password: PASSWORD } });
  return client;
}

beforeAll(async () => {
  s = openTestServices();
  server = await startTestServer(s);
  const anaId = await createAccount(s.identity, {
    name: 'Ana',
    email: 'ana@example.com',
    role: 'member',
    password: PASSWORD,
  });
  const bobId = await createAccount(s.identity, {
    name: 'Bob',
    email: 'bob@example.com',
    role: 'member',
    password: PASSWORD,
  });
  ana = await signedIn('ana@example.com');
  bob = await signedIn('bob@example.com');
  const ws = s.wf.createWorkspace('Deals', '', {
    members: { [anaId]: 'owner', [bobId]: 'editor' },
  }).id;
  const file = await s.wf.addFile(ws, 'Book.xlsx', await makeXlsx({ S: [[1, 2]] }), anaId);
  // Ana's write, done under her key; Bob's own, done under a key since expired
  for (const [client, key, owner] of [
    [ana, ANAS_KEY, anaId],
    [bob, EXPIRED, bobId],
  ] as const) {
    const draft = s.wf.startDraft(file.id, key, owner);
    const reply = await client.call('POST', `/drafts/${draft.id}/edits`, {
      json: {
        edits: [{ kind: 'set', sheet: 'S', addr: 'A1', input: key.slice(0, 3) }],
        message: 'e',
        headVersionId: s.wf.draft(draft.id).headVersionId,
      },
      headers: { [IDEMPOTENCY_HEADER]: key },
    });
    expect(reply.status, JSON.stringify(reply.json)).toBe(200);
  }
  (s.db as unknown as { sql: Connection }).sql.run(
    'UPDATE idempotency_keys SET expires_at = 1 WHERE key = ?',
    EXPIRED,
  );
  // each asks once first, so that a session's first use is not part of what is compared
  await ana.call('GET', `/idempotency/${ANAS_KEY}`);
  await bob.call('GET', `/idempotency/${NEVER_SENT}`);
}, PATIENT_TEST_MS);

afterAll(async () => {
  await server.close();
  await s.close();
}, PATIENT_TEST_MS);

/** Bob's answer for `key`, and the statements the server ran to give it. */
async function asked(key: string) {
  const ran: string[] = [];
  const proto = Connection.prototype as unknown as { prepare(sql: string): unknown };
  const original = proto.prepare;
  const spy = vi.spyOn(proto, 'prepare').mockImplementation(function (this: unknown, sql: string) {
    ran.push(sql.replace(/\s+/g, ' '));
    return original.call(this, sql);
  });
  try {
    const reply = await bob.call('GET', `/idempotency/${key}`);
    const headers = [...reply.headers.entries()]
      .filter(([name]) => !['date', 'x-request-id'].includes(name))
      .map(([name, value]) => `${name}: ${value}`);
    const json = { ...(reply.json as Record<string, unknown>) };
    return { status: reply.status, json, bytes: reply.bytes.length, headers, ran };
  } finally {
    spy.mockRestore();
  }
}

describe('the status of a key', () => {
  it('is told to its owner', async () => {
    const reply = await ana.call('GET', `/idempotency/${ANAS_KEY}`);
    expect(reply.json).toMatchObject({ state: 'done', status: 200 });
  });

  it('is the same, in answer and in work, for another person’s key, a key never sent and an expired one', async () => {
    const theirs = await asked(ANAS_KEY);
    const never = await asked(NEVER_SENT);
    const expired = await asked(EXPIRED);
    expect(theirs.json).toEqual({ state: 'none' });
    for (const [what, other] of [
      ['never sent', never],
      ['expired', expired],
    ] as const) {
      expect(theirs.status, what).toBe(other.status);
      expect(theirs.json, what).toEqual(other.json);
      expect(theirs.bytes, what).toBe(other.bytes);
      expect(theirs.headers, what).toEqual(other.headers);
      expect(theirs.ran, `${what}: the statements run`).toEqual(other.ran);
    }
    expect(
      theirs.ran.some((sql) => sql.includes('FROM idempotency_keys')),
      'the key was looked up',
    ).toBe(true);
  });

  it('is looked up by the person and the key together, so another’s row is never reached', () => {
    const sql = (s.db as unknown as { sql: Connection }).sql;
    const plan = sql.all<{ detail: string }>(
      `EXPLAIN QUERY PLAN SELECT status, claimed_by AS claimedBy, response_status AS responseStatus,
              response_body AS responseBody, workspace_id AS workspaceId
       FROM idempotency_keys WHERE user_id = ? AND key = ? AND expires_at > ?`,
      'bob',
      ANAS_KEY,
      Date.now(),
    );
    expect(plan.map((p) => p.detail)).toEqual([
      'SEARCH idempotency_keys USING PRIMARY KEY (user_id=? AND key=?)',
    ]);
  });

  it('says done for as long as the key is kept: a write under a key first sent within IDEMPOTENCY_HOURS is never none', async () => {
    const sql = (s.db as unknown as { sql: Connection }).sql;
    const row = sql.get<{ createdAt: number; expiresAt: number }>(
      'SELECT created_at AS createdAt, expires_at AS expiresAt FROM idempotency_keys WHERE key = ?',
      ANAS_KEY,
    );
    // kept from when it was first sent, for the hours the contract names
    expect(row && row.expiresAt - row.createdAt).toBe(IDEMPOTENCY_HOURS * 3_600_000);
    const at = (expiresAt: number) =>
      sql.run('UPDATE idempotency_keys SET expires_at = ? WHERE key = ?', expiresAt, ANAS_KEY);
    try {
      at(Date.now() + 1000);
      expect((await ana.call('GET', `/idempotency/${ANAS_KEY}`)).json).toMatchObject({
        state: 'done',
      });
      // past it the server cannot tell: the row is gone, as an unknown key's is
      at(Date.now() - 1);
      expect((await ana.call('GET', `/idempotency/${ANAS_KEY}`)).json).toEqual({ state: 'none' });
    } finally {
      at(row?.expiresAt ?? 0);
    }
  });
});
