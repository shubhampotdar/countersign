/**
 * `Idempotency-Key` on the routes that store a version or merge: a write
 * whose answer was lost can be asked again with the same key, and is done
 * once. After a success, the same answer; while the first runs, 409
 * `in_progress`; the key on another request, 422; a refusal is not kept, so
 * asking again runs it again; a key is a person's own, for 24 hours.
 */
import { afterAll, afterEach, beforeAll, describe, expect, it, vi } from 'vitest';
import { requestHash } from '../../src/server/api/idempotency';
import type { Connection } from '../../src/server/db/connection';
import { IdempotencyKeys } from '../../src/server/db/tables/idempotency-keys';
import { makeXlsx } from '../helpers';
import {
  ApiClient,
  openTestServices,
  shown,
  startTestServer,
  type TestServer,
  type TestServices,
  PATIENT,
  PATIENT_TEST_MS,
} from './harness';

let s: TestServices;
let server: TestServer;
const as: Record<string, ApiClient> = {};
let workspaceId = 0;

beforeAll(async () => {
  s = openTestServices();
  server = await startTestServer(s);
  const hash = await s.identity.passwords.hash('a long password');
  for (const id of ['ana', 'ben', 'vp']) {
    s.db.users.insertAccount({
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
    as[id] = new ApiClient(server);
    await as[id].call('POST', '/auth/sign-in', {
      json: { email: `${id}@example.com`, password: 'a long password' },
    });
  }
  workspaceId = s.wf.createWorkspace('Deals', '', {
    members: { ana: 'owner', ben: 'editor', vp: 'owner' },
  }).id;
}, PATIENT_TEST_MS);
afterEach(() => vi.restoreAllMocks());
afterAll(async () => {
  await server.close();
  s.close();
}, PATIENT_TEST_MS);

/** A promise to hold the engine on, and what lets it go. */
class Gate {
  release: () => void = () => undefined;
  readonly held = new Promise<void>((resolve) => {
    this.release = resolve;
  });
}

let n = 0;
const key = () => `attempt-${String(++n).padStart(4, '0')}-of-a-save`;
const headers = (k: string) => ({ 'Idempotency-Key': k });

async function draft() {
  const file = await s.wf.addFile(
    workspaceId,
    `Book ${++n}.xlsx`,
    await makeXlsx({ S: [[1, 2]] }),
    'ana',
  );
  const made = s.wf.startDraft(file.id, 'd', 'ana');
  return { file, draftId: made.id };
}
const head = (draftId: number) => s.wf.draft(draftId).headVersionId;
const versions = (draftId: number) => s.db.versions.countInDraft(draftId);
const save = (
  who: string,
  draftId: number,
  k: string | undefined,
  input = '5',
  at = head(draftId),
) =>
  as[who].call('POST', `/drafts/${draftId}/edits`, {
    json: {
      edits: [{ kind: 'set', sheet: 'S', addr: 'A1', input }],
      message: 'm',
      headVersionId: at,
    },
    ...(k ? { headers: headers(k) } : {}),
  });

it('answers a repeat after a success with the same answer, and saves once', async () => {
  const { draftId } = await draft();
  const k = key();
  const at = head(draftId);
  const first = await save('ana', draftId, k, '5', at);
  expect(first.status).toBe(200);
  const again = await save('ana', draftId, k, '5', at);
  expect(again.status).toBe(200);
  expect(again.json).toEqual(first.json);
  expect(again.headers.get('Idempotent-Replay')).toBe('true');
  expect(versions(draftId)).toBe(1);
});

it('does not keep a refusal: asked again, the request runs again', async () => {
  const { draftId } = await draft();
  const k = key();
  const stale = head(draftId);
  await s.wf.editDraft(
    draftId,
    [{ kind: 'set', sheet: 'S', addr: 'B1', input: '9' }],
    'theirs',
    'ana',
  );
  const refused = await save('ana', draftId, k, '5', stale);
  expect(refused.status).toBe(409);
  expect(refused.json).toMatchObject({ reason: 'head_moved' });
  // nothing was saved, so nothing is kept: the same request is refused again, as things are
  const again = await save('ana', draftId, k, '5', stale);
  expect(again.status).toBe(409);
  expect(again.headers.get('Idempotent-Replay')).toBeNull();
  expect(versions(draftId)).toBe(1);
});

it('merges once, and a merge refused by a rule runs again once the rule is met', async () => {
  const { file, draftId } = await draft();
  await s.wf.editDraft(draftId, [{ kind: 'set', sheet: 'S', addr: 'A1', input: '7' }], 'e', 'ana');
  const cr = await s.wf.openChangeRequest(draftId, 'r', '', [], 'ana');
  const k = key();
  // the same request each time: what the merge page was shown
  const body = { resolutions: {}, ...shown.merge(s, cr.id) };
  const merge = () =>
    as.vp.call('POST', `/change-requests/${cr.id}/merge`, {
      json: body,
      headers: headers(k),
    });
  const blocked = await merge();
  expect(blocked.status, JSON.stringify(blocked.json)).toBe(409);
  s.wf.review(cr.id, 'approved', '', 'vp', head(draftId));
  const merged = await merge();
  expect(merged.status, JSON.stringify(merged.json)).toBe(200);
  const mainAfter = s.wf.file(file.id).mainVersionId;
  const again = await merge();
  expect(again.status).toBe(200);
  expect(again.json).toEqual(merged.json);
  expect(s.wf.file(file.id).mainVersionId).toBe(mainAfter);
});

it('answers a repeat while the first is still running with 409 in_progress, then with its answer', async () => {
  const { draftId } = await draft();
  const k = key();
  const at = head(draftId);
  const run = s.engine.run.bind(s.engine);
  const gate = new Gate();
  const { held, release } = gate;
  let started = false;
  vi.spyOn(s.engine, 'run').mockImplementation((async (name: string, args: unknown) => {
    if (name === 'editCells') {
      started = true;
      await held;
    }
    return run(name as never, args as never);
  }) as typeof s.engine.run);
  const first = save('ana', draftId, k, '5', at);
  await vi.waitFor(() => expect(started).toBe(true), PATIENT);
  const meanwhile = await save('ana', draftId, k, '5', at);
  expect(meanwhile.status).toBe(409);
  expect(meanwhile.json).toMatchObject({ reason: 'in_progress' });
  release();
  expect((await first).status).toBe(200);
  const after = await save('ana', draftId, k, '5', at);
  expect(after.status).toBe(200);
  expect(after.json).toEqual((await first).json);
  expect(versions(draftId)).toBe(1);
});

it('refuses the same key on a different request with 422', async () => {
  const { draftId } = await draft();
  const k = key();
  const at = head(draftId);
  expect((await save('ana', draftId, k, '5', at)).status).toBe(200);
  const other = await save('ana', draftId, k, '6', at);
  expect(other.status).toBe(422);
  expect(other.json).toMatchObject({ code: 'key_reused' });
  expect(versions(draftId)).toBe(1);
});

it('forgets a key after a day: the same key then runs as new', async () => {
  const { draftId } = await draft();
  const k = key();
  expect((await save('ana', draftId, k, '5')).status).toBe(200);
  const later = Date.now() + 25 * 60 * 60 * 1000;
  vi.spyOn(Date, 'now').mockReturnValue(later);
  const again = await save('ana', draftId, k, '6');
  expect(again.status).toBe(200);
  expect(again.headers.get('Idempotent-Replay')).toBeNull();
  expect(versions(draftId)).toBe(2);
  // and housekeeping forgets the expired ones
  vi.restoreAllMocks();
  expect(s.db.idempotency.prune(later + 25 * 60 * 60 * 1000)).toBeGreaterThan(0);
});

it('keeps each person’s keys apart', async () => {
  const { draftId } = await draft();
  const k = key();
  expect((await save('ana', draftId, k, '5')).status).toBe(200);
  // the same key from someone else is theirs: their save runs
  const theirs = await save('vp', draftId, k, '6');
  expect(theirs.status).toBe(200);
  expect(theirs.headers.get('Idempotent-Replay')).toBeNull();
  expect(versions(draftId)).toBe(2);
});

it('refuses a key of the wrong shape, and does as before without one', async () => {
  const { draftId } = await draft();
  const short = await save('ana', draftId, 'too-short');
  expect(short.status).toBe(400);
  expect(short.json).toMatchObject({ fields: [{ path: 'Idempotency-Key' }] });
  expect((await save('ana', draftId, undefined)).status).toBe(200);
  expect((await save('ana', draftId, undefined, '6')).status).toBe(200);
  expect(versions(draftId)).toBe(2);
});

it('adds a new file once, and tells another file under the same key from the first', async () => {
  const k = key();
  const name = `Upload ${++n}.xlsx`;
  // each workbook made once: a zip made a second later has other bytes
  const books = new Map<number, Buffer>();
  const form = async (value: number) => {
    if (!books.has(value)) books.set(value, await makeXlsx({ S: [[value]] }));
    const f = new FormData();
    f.append('file', new Blob([new Uint8Array(books.get(value) as Buffer)]), name);
    return f;
  };
  const add = async (value: number) =>
    as.ana.call('POST', `/workspaces/${workspaceId}/files`, {
      form: await form(value),
      headers: headers(k),
    });
  const first = await add(1);
  expect(first.status).toBe(200);
  const again = await add(1);
  expect(again.json).toEqual(first.json);
  expect(again.headers.get('Idempotent-Replay')).toBe('true');
  // same name, other bytes: another request
  expect((await add(2)).status).toBe(422);
  expect(s.db.files.inWorkspace(workspaceId).filter((f) => f.name === name)).toHaveLength(1);
});

/** The key table as another process start sees it: its claims are its own. */
const asAnotherStart = (): IdempotencyKeys =>
  new IdempotencyKeys((s.db as unknown as { sql: Connection }).sql, 'an-earlier-start');

it('lets go of a claim a stopped process left running, when it is met', async () => {
  const { draftId } = await draft();
  const k = key();
  const at = head(draftId);
  const body = {
    edits: [{ kind: 'set', sheet: 'S', addr: 'A1', input: '5' }],
    message: 'm',
    headVersionId: at,
  };
  // the process before this one claimed the key, then stopped before its write committed
  const hash = requestHash(
    'POST /drafts/:id/edits',
    { id: draftId },
    { ...body, message: 'm' },
    {},
  );
  expect(asAnotherStart().begin('ana', k, hash, Date.now(), Date.now() + 3.6e6).state).toBe('new');
  const after = await save('ana', draftId, k, '5', at);
  expect(after.status, JSON.stringify(after.json)).toBe(200);
  expect(versions(draftId)).toBe(1);
});

it('lets go of every claim the last run left, when the server starts', () => {
  const earlier = asAnotherStart();
  const now = Date.now();
  earlier.begin('ana', 'left-running-by-the-last-run', 'h', now, now + 3.6e6);
  earlier.begin('ana', 'kept-answer-of-the-last-run', 'h', now, now + 3.6e6);
  earlier.finish(
    {
      userId: 'ana',
      key: 'kept-answer-of-the-last-run',
      hash: 'h',
      now,
      expiresAt: now + 3.6e6,
      workspaceId,
    },
    200,
    '{}',
  );
  expect(s.db.idempotency.releaseAbandoned()).toBe(1);
  // a kept answer went with its write: it stays
  expect(s.db.idempotency.begin('ana', 'kept-answer-of-the-last-run', 'h', now, now + 1)).toEqual({
    state: 'done',
    status: 200,
    body: '{}',
  });
});

it('lets go of the claim when the worker dies before the write, so asking again saves', async () => {
  const { draftId } = await draft();
  const k = key();
  const at = head(draftId);
  vi.spyOn(s.engine, 'run').mockImplementationOnce((async () => {
    throw new Error('The worker stopped');
  }) as typeof s.engine.run);
  const died = await save('ana', draftId, k, '5', at);
  expect(died.status).toBe(500);
  expect(versions(draftId)).toBe(0);
  vi.restoreAllMocks();
  const again = await save('ana', draftId, k, '5', at);
  expect(again.status, JSON.stringify(again.json)).toBe(200);
  expect(again.headers.get('Idempotent-Replay')).toBeNull();
  expect(versions(draftId)).toBe(1);
});

/** What `who` is told became of their key `k`. */
const outcome = async (who: string, k: string) => {
  const got = await as[who].call('GET', `/idempotency/${encodeURIComponent(k)}`);
  expect(got.status, JSON.stringify(got.json)).toBe(200);
  return got.json as { state: string; status?: number; body?: unknown };
};

describe('asking what became of a key', () => {
  it('gives the kept answer after a success, as asking again would', async () => {
    const { draftId } = await draft();
    const k = key();
    const saved = await save('ana', draftId, k);
    expect(await outcome('ana', k)).toEqual({
      state: 'done',
      status: 200,
      body: saved.json,
      canOpen: true,
    });
  });

  it('gives the kept answer only while the asker may still open what it names', async () => {
    const { draftId } = await draft();
    const k = key();
    const saved = await save('ana', draftId, k);
    expect(saved.status).toBe(200);
    s.db.members.remove(workspaceId, 'ana');
    try {
      // the write happened, and that is all that is said: not none, which would invite a resend
      expect(await outcome('ana', k)).toEqual({
        state: 'done',
        status: 200,
        body: null,
        canOpen: false,
      });
      // asked again with the key, the route refuses as it does anyone outside the workspace
      expect((await save('ana', draftId, k)).status).toBe(404);
    } finally {
      s.db.members.put(workspaceId, 'ana', 'owner');
    }
    expect(await outcome('ana', k)).toEqual({
      state: 'done',
      status: 200,
      body: saved.json,
      canOpen: true,
    });
  });

  it('says running while the first request is being worked on', async () => {
    const { draftId } = await draft();
    const k = key();
    const run = s.engine.run.bind(s.engine);
    const { held, release } = new Gate();
    let started = false;
    vi.spyOn(s.engine, 'run').mockImplementation((async (name: string, args: unknown) => {
      if (name === 'editCells') {
        started = true;
        await held;
      }
      return run(name as never, args as never);
    }) as typeof s.engine.run);
    const first = save('ana', draftId, k);
    await vi.waitFor(() => expect(started).toBe(true), PATIENT);
    expect(await outcome('ana', k)).toEqual({ state: 'running' });
    release();
    expect((await first).status).toBe(200);
    expect((await outcome('ana', k)).state).toBe('done');
  });

  it('keeps the answer of a write whose claim was let go while it ran', async () => {
    const { draftId } = await draft();
    const k = key();
    const at = head(draftId);
    const run = s.engine.run.bind(s.engine);
    const { held, release } = new Gate();
    let started = false;
    vi.spyOn(s.engine, 'run').mockImplementation((async (name: string, args: unknown) => {
      if (name === 'editCells') {
        started = true;
        await held;
      }
      return run(name as never, args as never);
    }) as typeof s.engine.run);
    const first = save('ana', draftId, k, '5', at);
    await vi.waitFor(() => expect(started).toBe(true), PATIENT);
    // what a second server on the same folder did at its start (now refused: serve.ts)
    asAnotherStart().releaseAbandoned();
    release();
    const saved = await first;
    expect(saved.status).toBe(200);
    expect(await outcome('ana', k)).toEqual({
      state: 'done',
      status: 200,
      body: saved.json,
      canOpen: true,
    });
    const again = await save('ana', draftId, k, '5', at);
    expect(again.status).toBe(200);
    expect(again.headers.get('Idempotent-Replay')).toBe('true');
    expect(again.json).toEqual(saved.json);
    expect(versions(draftId)).toBe(1);
  });

  it('says none after a refusal and after a failure: nothing was written', async () => {
    const { draftId } = await draft();
    const refused = key();
    const stale = head(draftId);
    await s.wf.editDraft(
      draftId,
      [{ kind: 'set', sheet: 'S', addr: 'B1', input: '9' }],
      'e',
      'ana',
    );
    expect((await save('ana', draftId, refused, '5', stale)).status).toBe(409);
    expect(await outcome('ana', refused)).toEqual({ state: 'none' });

    const failed = key();
    vi.spyOn(s.engine, 'run').mockImplementationOnce((async () => {
      throw new Error('The worker stopped');
    }) as typeof s.engine.run);
    expect((await save('ana', draftId, failed)).status).toBe(500);
    expect(await outcome('ana', failed)).toEqual({ state: 'none' });
    expect(versions(draftId)).toBe(1);
  });

  it('says none for another person’s key, a key never sent and an expired one', async () => {
    const { draftId } = await draft();
    const k = key();
    expect((await save('ana', draftId, k)).status).toBe(200);
    expect(await outcome('vp', k)).toEqual({ state: 'none' });
    expect(await outcome('ana', key())).toEqual({ state: 'none' });
    vi.spyOn(Date, 'now').mockReturnValue(Date.now() + 25 * 60 * 60 * 1000);
    expect(await outcome('ana', k)).toEqual({ state: 'none' });
  });

  it('says none for a claim a stopped process left, before and after the restart lets it go', async () => {
    const k = key();
    const now = Date.now();
    asAnotherStart().begin('ana', k, 'h', now, now + 3.6e6);
    expect(await outcome('ana', k)).toEqual({ state: 'none' });
    s.db.idempotency.releaseAbandoned();
    expect(await outcome('ana', k)).toEqual({ state: 'none' });
  });

  it('takes any key the header takes, and refuses one of the wrong shape with 400', async () => {
    const { draftId } = await draft();
    const k = `odd/key?with#signs%${++n}`;
    expect((await save('ana', draftId, k)).status).toBe(200);
    expect((await outcome('ana', k)).state).toBe('done');
    const short = await as.ana.call('GET', '/idempotency/too-short');
    expect(short.status).toBe(400);
    expect(short.json).toMatchObject({ code: 'invalid_request', fields: [{ path: 'key' }] });
  });
});

it('names the author of a draft’s newest version on the draft page, even once they have left', async () => {
  const { draftId } = await draft();
  // an owner saves while ana's answer is lost; ana asks for the draft to see whose version is newer
  expect((await save('vp', draftId, key())).status).toBe(200);
  s.db.members.remove(workspaceId, 'vp');
  const page = await as.ana.call('GET', `/drafts/${draftId}`);
  const { head: newest, users } = page.json as {
    head: { id: number; authorId: string };
    users: Record<string, { name: string }>;
  };
  expect(newest.id).toBe(s.wf.draft(draftId).headVersionId);
  expect(newest.authorId).toBe('vp');
  expect(users.vp?.name).toBe('vp');
  s.db.members.put(workspaceId, 'vp', 'owner');
});
