/**
 * The commit is a write's outcome. For every route that keeps its answer
 * under an Idempotency-Key, something goes wrong at each step after the
 * write commits: the step fails (a worker that died), or the client goes away
 * while it runs. Every time, the write is there once, its success is on the
 * audit log once and no refusal is, and the same key gives back the success.
 *
 * The steps after a commit: the checks of a change request's new version
 * (`checks`), the key outputs moved to a merged version (`outputPositions`),
 * and the upload's staging file let go (`discard`).
 *
 * And before it: the client hangs up while its body is still being sent, or
 * goes away while the engine works. Every time, the write is made once at
 * most, the key's status says what happened (`done` with the success, or
 * `none`), and the same key then gives one write in all.
 */
import { request as httpRequest } from 'node:http';
import { readFileSync } from 'node:fs';
import path from 'node:path';
import { afterAll, afterEach, beforeAll, describe, expect, it, vi } from 'vitest';
import { currentRequest } from '../../src/server/work/request-context';
import { makeXlsx } from '../helpers';
import {
  ApiClient,
  openTestServices,
  type Reply,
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
  for (const id of ['ana', 'vp']) {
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
  workspaceId = s.wf.createWorkspace('Deals', '', { members: { ana: 'owner', vp: 'owner' } }).id;
}, PATIENT_TEST_MS);
afterEach(() => vi.restoreAllMocks());
afterAll(async () => {
  await server.close();
  s.close();
}, PATIENT_TEST_MS);

const EXAMPLES = path.join(import.meta.dirname, '../../examples');
const example = (name: string): Buffer => readFileSync(path.join(EXAMPLES, name));
let n = 0;
const head = (draftId: number): number => s.wf.draft(draftId).headVersionId;
const sql = (): { get: (q: string, ...a: unknown[]) => { n: number } } =>
  (s.db as unknown as { sql: { get: (q: string, ...a: unknown[]) => { n: number } } }).sql;
const audited = (action: string, since: number): number =>
  sql().get('SELECT count(*) AS n FROM audit_events WHERE action = ? AND id > ?', action, since).n;
const lastAudit = (): number => sql().get('SELECT coalesce(max(id), 0) AS n FROM audit_events').n;
const refusalsSince = (since: number): number =>
  sql().get(
    "SELECT count(*) AS n FROM audit_events WHERE action LIKE '%-refused' AND id > ?",
    since,
  ).n;
const runningChecks = (): number =>
  sql().get("SELECT count(*) AS n FROM check_runs WHERE status = 'running'").n;

/** A workbook draft with a version, and a change request open on it (so a new version is checked). */
async function workbookUnderReview() {
  const file = await s.wf.addFile(
    workspaceId,
    `Book ${++n}.xlsx`,
    await makeXlsx({ S: [[1, 2]] }),
    'ana',
  );
  const draft = s.wf.startDraft(file.id, 'd', 'ana');
  await s.wf.editDraft(
    draft.id,
    [{ kind: 'set', sheet: 'S', addr: 'A1', input: '5' }],
    'v1',
    'ana',
  );
  const cr = await s.wf.openChangeRequest(draft.id, 'r', '', [], 'ana');
  return { file, draftId: draft.id, cr };
}

/** The workspace's newest file. */
const newestFile = (): number =>
  Math.max(0, ...s.db.files.inWorkspace(workspaceId).map((f) => f.id));

interface Case {
  /** the request, under `key` */
  send(key: string, signal?: AbortSignal): Promise<Reply>;
  /** how many of what the write adds there are: one more once it has committed */
  written(): number;
  /** the id the success answers with, as it was written */
  answeredId(): number;
  idOf(reply: Reply): number;
  /** the success's entry on the audit log, for a route that has one */
  success?: string;
  /** who sends it: the key is theirs */
  who?: 'ana' | 'vp';
}

/** What the sender's key says became of it. */
async function keyStatus(c: Case, key: string): Promise<{ state: string; body?: unknown }> {
  const reply = await as[c.who ?? 'ana'].call('GET', `/idempotency/${key}`);
  return reply.json as { state: string; body?: unknown };
}

/**
 * Whether the key still says running, read with the write in one synchronous turn (the server
 * shares this process and database): while it says running, nothing is written.
 */
function keyAndWrite(c: Case, key: string, before: number): { running: boolean } {
  const state = s.db.idempotency.outcome(c.who ?? 'ana', key, Date.now()).state;
  const written = c.written();
  if (state === 'running') expect(written, 'written while it says running').toBe(before);
  return { running: state === 'running' };
}

const versionId = (reply: Reply): number => (reply.json as { id: number }).id;

const ROUTES: Record<string, { steps: string[]; setup: () => Promise<Case> }> = {
  'workbook save': {
    steps: ['checks'],
    setup: async () => {
      const { draftId } = await workbookUnderReview();
      const at = head(draftId);
      const input = String(1000 + ++n);
      return {
        send: (key, signal) =>
          as.ana.call('POST', `/drafts/${draftId}/edits`, {
            json: {
              edits: [{ kind: 'set', sheet: 'S', addr: 'B1', input }],
              message: 'm',
              headVersionId: at,
            },
            headers: { 'Idempotency-Key': key },
            signal,
          }),
        written: () => s.db.versions.countInDraft(draftId),
        answeredId: () => head(draftId),
        idOf: versionId,
      };
    },
  },
  'document save': {
    steps: ['checks'],
    setup: async () => {
      const file = await s.wf.addFile(
        workspaceId,
        `Lease ${++n}.docx`,
        example('Office Lease - as sent to tenant.docx'),
        'ana',
      );
      const draft = s.wf.startDraft(file.id, 'd', 'ana');
      await s.wf.addDraftVersion(
        draft.id,
        example('Office Lease - edited.docx'),
        'v1',
        'ana',
        'upload',
        'Lease.docx',
      );
      await s.wf.openChangeRequest(draft.id, 'r', '', [], 'ana');
      const at = head(draft.id);
      const text = `Mine ${++n}`;
      return {
        send: (key, signal) =>
          as.ana.call('POST', `/drafts/${draft.id}/doc-edits`, {
            json: { blocks: [{ index: 0, text }], message: 'm', headVersionId: at },
            headers: { 'Idempotency-Key': key },
            signal,
          }),
        written: () => s.db.versions.countInDraft(draft.id),
        answeredId: () => head(draft.id),
        idOf: versionId,
      };
    },
  },
  upload: {
    steps: ['checks', 'discard'],
    setup: async () => {
      const { draftId } = await workbookUnderReview();
      const at = head(draftId);
      const bytes = await makeXlsx({ S: [[++n, 2]] });
      return {
        send: (key, signal) => {
          const form = new FormData();
          form.append('file', new Blob([new Uint8Array(bytes)]), 'Book.xlsx');
          form.append('message', 'm');
          form.append('headVersionId', String(at));
          return as.ana.call('POST', `/drafts/${draftId}/versions`, {
            form,
            headers: { 'Idempotency-Key': key },
            signal,
          });
        },
        written: () => s.db.versions.countInDraft(draftId),
        answeredId: () => head(draftId),
        idOf: versionId,
      };
    },
  },
  'placed copy': {
    steps: ['checks'],
    setup: async () => {
      const { file, draftId } = await workbookUnderReview();
      const copy = await s.wf.stampedDownload(head(draftId), 'ana');
      const form = new FormData();
      form.append('file', new Blob([new Uint8Array(copy)]), 'Book.xlsx');
      const placed = (await as.ana.call('POST', `/files/${file.id}/place`, { form })).json as {
        token: string;
        version: { id: number };
      };
      return {
        send: (key, signal) =>
          as.ana.call('POST', `/files/${file.id}/place/draft`, {
            json: {
              token: placed.token,
              versionId: placed.version.id,
              name: '',
              message: '',
              originalName: 'Book.xlsx',
            },
            headers: { 'Idempotency-Key': key },
            signal,
          }),
        written: () => s.db.versions.countInDraft(draftId),
        answeredId: () => head(draftId),
        idOf: (reply) => (reply.json as { version: { id: number } }).version.id,
      };
    },
  },
  'new file': {
    steps: ['discard'],
    setup: async () => {
      const name = `Added ${++n}.xlsx`;
      const bytes = await makeXlsx({ S: [[n]] });
      return {
        send: (key, signal) => {
          const form = new FormData();
          form.append('file', new Blob([new Uint8Array(bytes)]), name);
          return as.ana.call('POST', `/workspaces/${workspaceId}/files`, {
            form,
            headers: { 'Idempotency-Key': key },
            signal,
          });
        },
        written: () => s.db.files.inWorkspace(workspaceId).length,
        answeredId: newestFile,
        idOf: versionId,
      };
    },
  },
  merge: {
    steps: ['outputPositions'],
    setup: async () => {
      const { file, draftId, cr } = await workbookUnderReview();
      await s.wf.addKeyOutput(file.id, { sheet: 'S', r: 0, c: 1, label: 'out' }, 'ana');
      s.wf.review(cr.id, 'approved', '', 'vp', head(draftId));
      const body = { resolutions: {}, ...shown.merge(s, cr.id) };
      return {
        send: (key, signal) =>
          as.vp.call('POST', `/change-requests/${cr.id}/merge`, {
            json: body,
            headers: { 'Idempotency-Key': key },
            signal,
          }),
        written: () =>
          sql().get(
            'SELECT count(*) AS n FROM versions WHERE file_id = ? AND draft_id IS NULL',
            file.id,
          ).n,
        answeredId: () => s.wf.file(file.id).mainVersionId,
        idOf: versionId,
        success: 'merged',
        who: 'vp',
      };
    },
  },
};

/**
 * Something goes wrong at `step`, once the write has committed (`written`
 * moved from `before`): it throws, or `leave` is called and the step goes on.
 */
function atStep(
  step: string,
  committed: () => boolean,
  wrong: { fail: true } | { leave: () => Promise<void> },
): void {
  const strike = async (): Promise<void> => {
    if ('fail' in wrong) throw new Error('The worker stopped');
    await wrong.leave();
  };
  let struck = false;
  const now = (): boolean => !struck && committed() && (struck = true);
  if (step === 'discard') {
    const discard = s.blobs.deleteStaged.bind(s.blobs);
    vi.spyOn(s.blobs, 'deleteStaged').mockImplementation(async (file) => {
      if (now()) await strike();
      return discard(file);
    });
    return;
  }
  const run = s.engine.run.bind(s.engine);
  vi.spyOn(s.engine, 'run').mockImplementation((async (name: string, args: unknown) => {
    if (name === step && now()) await strike();
    return run(name as never, args as never);
  }) as typeof s.engine.run);
}

/** From inside the request's work: once the server has seen its client go (the request's signal). */
async function clientGone(): Promise<void> {
  const signal = currentRequest()?.signal;
  if (!signal) throw new Error('Not in a request');
  if (signal.aborted) return;
  await new Promise<void>((resolve) =>
    signal.addEventListener('abort', () => resolve(), { once: true }),
  );
}

describe.each(Object.entries(ROUTES))('%s', (_name, { steps, setup }) => {
  describe.each(steps)('at %s, after the commit', (step) => {
    it.each(['fails', 'loses its client'])(
      '%s: written once, on the record, replayed',
      async (how) => {
        const c = await setup();
        const key = `after-commit-${String(++n).padStart(4, '0')}-${step}`;
        const before = c.written();
        const since = lastAudit();
        const client = new AbortController();
        atStep(
          step,
          () => c.written() !== before,
          how === 'fails'
            ? { fail: true }
            : {
                // after the commit the request is no longer aborted: the step simply goes on
                leave: async () => client.abort(),
              },
        );
        const first = await c.send(key, client.signal).catch(() => null);
        // a request whose client left goes on to its end: its key done, its checks over, on the log
        await vi.waitFor(async () => {
          expect(c.written()).toBe(before + 1);
          expect((await keyStatus(c, key)).state).toBe('done');
          expect(runningChecks()).toBe(0);
          if (c.success) expect(audited(c.success, since)).toBe(1);
        }, PATIENT);
        // the write is there, once, and its key says so, with the success
        expect(c.written(), JSON.stringify(first && [first.status, first.json])).toBe(before + 1);
        const status = await keyStatus(c, key);
        expect(status.state).toBe('done');
        expect(c.idOf({ json: status.body } as Reply)).toBe(c.answeredId());
        // a failure after the commit is not the request's answer
        if (how === 'fails') expect(first?.status, JSON.stringify(first?.json)).toBe(200);
        // its success on the audit log once, and no refusal
        if (c.success) expect(audited(c.success, since)).toBe(1);
        expect(refusalsSince(since)).toBe(0);
        // checks that could not run say so, rather than running for ever
        expect(runningChecks()).toBe(0);
        vi.restoreAllMocks();
        // the same key gives back the success
        const again = await c.send(key);
        expect(again.status, JSON.stringify(again.json)).toBe(200);
        expect(again.headers.get('Idempotent-Replay')).toBe('true');
        expect(c.idOf(again)).toBe(c.answeredId());
        if (first) expect(again.json).toEqual(first.json);
        if (c.success) expect(audited(c.success, since)).toBe(1);
      },
    );
  });
});

const always = (): boolean => true;

/** The next request sends half its body, then the client hangs up. */
function hangUpMidBody(): void {
  vi.spyOn(globalThis, 'fetch').mockImplementationOnce(async (input, init) => {
    const prepared = new Request(input as string, init);
    const bytes = Buffer.from(await prepared.arrayBuffer());
    const headers: Record<string, string> = Object.fromEntries(prepared.headers);
    headers['content-length'] = String(bytes.length);
    await new Promise<void>((resolve) => {
      const req = httpRequest(String(input), { method: prepared.method, headers });
      req.on('error', () => resolve());
      req.write(bytes.subarray(0, bytes.length >> 1), () =>
        setTimeout(() => {
          req.destroy();
          resolve();
        }, 100),
      );
    });
    throw new TypeError('The client hung up');
  });
}

/** The client goes away when the request first asks the engine for work, before the commit. */
function leaveDuringTheEngine(c: Case, before: number, client: AbortController): () => boolean {
  let left = false;
  const run = s.engine.run.bind(s.engine);
  vi.spyOn(s.engine, 'run').mockImplementation((async (name: string, args: unknown) => {
    if (!left && c.written() === before) {
      left = true;
      client.abort();
      await clientGone();
    }
    return run(name as never, args as never);
  }) as typeof s.engine.run);
  return () => left;
}

describe.each(Object.entries(ROUTES))('%s, before the commit', (_name, { setup }) => {
  it.each(['hangs up while sending its body', 'goes away while the engine works'])(
    'the client %s: written once at most, and its key says what happened',
    async (how) => {
      const c = await setup();
      const key = `before-commit-${String(++n).padStart(4, '0')}`;
      const before = c.written();
      const since = lastAudit();
      const client = new AbortController();
      let left = always;
      if (how === 'hangs up while sending its body') hangUpMidBody();
      else left = leaveDuringTheEngine(c, before, client);
      await c.send(key, client.signal).catch(() => null);
      vi.restoreAllMocks();
      expect(left(), 'the client left before the commit').toBe(true);
      // a request whose client left goes on; while it does its key says so, and nothing is written.
      // The key and the write are read together, in one turn: the write and the key's answer commit
      // in one transaction, so a commit lands before both reads or after both, never between
      await vi.waitFor(() => expect(keyAndWrite(c, key, before).running).toBe(false), PATIENT);
      const status = await keyStatus(c, key);
      const written = c.written() - before;
      expect(written, 'written at most once').toBeLessThanOrEqual(1);
      // once it is over, what the key says is what happened
      expect(status.state).toBe(written ? 'done' : 'none');
      if (written) expect(c.idOf({ json: status.body } as Reply)).toBe(c.answeredId());
      if (c.success) expect(audited(c.success, since)).toBe(written);
      // and the same key then gives one write in all
      const again = await c.send(key);
      expect(again.status, JSON.stringify(again.json)).toBe(200);
      expect(again.headers.get('Idempotent-Replay')).toBe(written ? 'true' : null);
      expect(c.written()).toBe(before + 1);
      expect(c.idOf(again)).toBe(c.answeredId());
      if (c.success) expect(audited(c.success, since)).toBe(1);
      console.info(`${_name}: the client ${how}: ${written ? 'written, kept' : 'nothing written'}`);
    },
  );
});
