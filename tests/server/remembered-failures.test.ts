/**
 * Which failures of engine work are remembered, and what asks again (review
 * 7, should 1). A failure that follows from the files and the limits (over a
 * size or work limit, a file the engine refuses) cannot change: remembered as
 * a result is, and Ask again may answer it from memory. Running out of time
 * depends on the machine (a busy server): remembered for reads, so a page
 * never pays for it again by itself, but Ask again and every act start the
 * work again, and a success replaces it. A failure that may not happen again
 * (the engine threw, a worker stopped) is remembered briefly, the same way.
 * What is about the moment or the asker (busy, a rate limit, a request gone)
 * is not remembered at all.
 *
 * The table is built from the error types: every error code the pool can
 * give, every refusal the engine can send, and the two failures that are not
 * either. A new code fails here until it is classified.
 */
import { EventEmitter } from 'node:events';
import type { Request, Response } from 'express';
import { afterEach, describe, expect, it, vi } from 'vitest';
import { HttpError, Refusal } from '../../src/server/errors';
import { RemoteError } from '../../src/server/log';
import type { EngineWork } from '../../src/server/work/engine-work';
import { ranOutOfTime } from '../../src/server/work/pool';
import { REFUSAL_CODES } from '../../src/server/work/protocol';
import { requestContext } from '../../src/server/work/request-context';
import { Results } from '../../src/server/workflow/results';
import { ErrorCode } from '../../src/shared/api/common';
import { makeXlsx } from '../helpers';
import {
  addPeople,
  ApiClient,
  openTestServices,
  startTestServer,
  PATIENT_TEST_MS,
} from './harness';

interface Rule {
  /** a read after it gives it again, starting nothing */
  remembered: boolean;
  /** Ask again (Cache-Control: no-cache) starts the work */
  askAgainStarts: boolean;
  /** an act (any request but a GET) starts the work */
  actStarts: boolean;
}

/** Follows from the files and the limits: it cannot change. */
const LASTING: Rule = { remembered: true, askAgainStarts: false, actStarts: false };
/** May not happen again: remembered for reads, tried again when asked for on purpose. */
const RETRIED: Rule = { remembered: true, askAgainStarts: true, actStarts: true };
/** About the moment or the asker: not remembered. */
const NOT_KEPT: Rule = { remembered: false, askAgainStarts: true, actStarts: true };

/** An error with each code, as the pool or the server hands it back. */
const BY_CODE: Record<ErrorCode, Rule> = {
  invalid_request: NOT_KEPT,
  unauthenticated: NOT_KEPT,
  forbidden: NOT_KEPT,
  not_found: NOT_KEPT,
  conflict: NOT_KEPT,
  // out of memory: a limit on what one task may take, set by the operator
  too_large: LASTING,
  // the server is busy, a person's share of the queue, a request that went
  rate_limited: NOT_KEPT,
  unavailable: NOT_KEPT,
  internal: NOT_KEPT,
  key_reused: NOT_KEPT,
  signed_in_as_another: NOT_KEPT,
  acting_as_required: NOT_KEPT,
  // decided on the request thread from the upload, never by the pool
  file_kind_mismatch: NOT_KEPT,
  // a busy machine: asking again may work
  timed_out: RETRIED,
};

/** The engine's refusal of a file, by its code: a function of the file and the limits. */
const BY_REFUSAL: Record<(typeof REFUSAL_CODES)[number], Rule> = {
  too_large: LASTING,
  invalid_request: LASTING,
};

const FAILURES: Array<{ name: string; make: () => unknown; rule: Rule }> = [
  ...ErrorCode.options.map((code) => ({
    name: `the pool's ${code}`,
    make: () => (code === 'timed_out' ? ranOutOfTime(1) : new HttpError(code, `${code}.`)),
    rule: BY_CODE[code],
  })),
  ...REFUSAL_CODES.map((code) => ({
    name: `the engine refuses the file (${code})`,
    make: () => new Refusal(code, `refused: ${code}.`),
    rule: BY_REFUSAL[code],
  })),
  {
    name: 'the engine throws',
    make: () => new RemoteError({ errorType: 'TypeError', stack: 'TypeError\n    at parse' }),
    rule: RETRIED,
  },
  {
    name: 'a worker stops',
    make: () => new Error('Terminating worker thread'),
    rule: RETRIED,
  },
];

/** Engine work that fails its first run as given, then succeeds. */
function onceFailing(error: unknown) {
  let runs = 0;
  const engine = {
    run: () => {
      runs++;
      return runs === 1 ? Promise.reject(error) : Promise.resolve('worked out');
    },
  } as unknown as EngineWork;
  return { engine, runs: () => runs };
}

type Asked = 'read' | 'ask again' | 'act';

/** Ask for the task as a request of this kind does, through the server's own request context. */
async function ask(results: Results, how: Asked): Promise<{ ok: boolean; value: unknown }> {
  const headers: Record<string, string> =
    how === 'ask again' ? { 'cache-control': 'no-cache' } : {};
  const req = {
    method: how === 'act' ? 'POST' : 'GET',
    get: (name: string) => headers[name.toLowerCase()],
  } as unknown as Request;
  const res = Object.assign(new EventEmitter(), { writableFinished: false }) as unknown as Response;
  let asked: Promise<unknown> = Promise.resolve();
  requestContext(() => 'ana')(req, res, () => {
    asked = results.of('diff' as never, { a: 'x', b: 'y' } as never);
  });
  return asked.then(
    (value) => ({ ok: true, value }),
    (error: unknown) => ({ ok: false, value: error }),
  );
}

describe('a failure of engine work, remembered or tried again', () => {
  it('classifies every kind of failure', () => {
    // a code added to the contract is decided here before it can pass
    expect(Object.keys(BY_CODE).toSorted()).toEqual(ErrorCode.options.toSorted());
  });

  it.each(FAILURES)('$name', async ({ make, rule }) => {
    const error = make();
    for (const [how, starts] of [
      ['read', !rule.remembered],
      ['ask again', rule.askAgainStarts],
      ['act', rule.actStarts],
    ] as const) {
      const work = onceFailing(error);
      const results = new Results(work.engine, 1 << 20);
      const first = await ask(results, 'read');
      expect(first, 'the first read meets it').toEqual({ ok: false, value: error });

      const next = await ask(results, how);
      expect(work.runs(), `${how}: starts the work again`).toBe(starts ? 2 : 1);
      if (!starts) {
        expect(next, `${how}: given from memory`).toEqual({ ok: false, value: error });
        continue;
      }
      expect(next, `${how}: the work done again`).toEqual({ ok: true, value: 'worked out' });
      // the success replaces what was remembered: a plain read now has it, starting nothing
      expect(await ask(results, 'read')).toEqual({ ok: true, value: 'worked out' });
      expect(work.runs(), `${how}: a read after the success`).toBe(2);
    }
  });

  it('starts work tried again once, however many ask again at once', async () => {
    let runs = 0;
    let finish: ((value: string) => void) | undefined;
    const engine = {
      run: () => {
        runs++;
        return runs === 1
          ? Promise.reject(ranOutOfTime(1))
          : new Promise<string>((resolve) => {
              finish = resolve;
            });
      },
    } as unknown as EngineWork;
    const results = new Results(engine, 1 << 20);
    await ask(results, 'read');
    const together = [ask(results, 'ask again'), ask(results, 'act'), ask(results, 'read')];
    await Promise.resolve();
    finish?.('worked out');
    for (const answer of await Promise.all(together))
      expect(answer).toEqual({ ok: true, value: 'worked out' });
    expect(runs).toBe(2);
  });

  it('tells running out of time from a limit, in its code and its words', () => {
    const timeout = ranOutOfTime(3);
    expect(timeout.code).toBe('timed_out');
    expect(timeout.status).toBe(503);
    expect(timeout.message).toMatch(/3 seconds/);
    expect(timeout.message).toMatch(/busy/);
    expect(timeout.message).toMatch(/[Aa]sk again/);
  });
});

/** A request whose draft is behind Main, so its page works out a real merge; and a signed-in client. */
async function world() {
  const services = openTestServices();
  const server = await startTestServer(services);
  const { wf } = services;
  services.db.users.insertAccount({
    id: 'ana',
    name: 'Ana Owner',
    title: '',
    team: '',
    initials: 'A',
    color: '#000',
    email: 'ana@example.com',
    role: 'member',
    passwordHash: await services.identity.passwords.hash('a long password'),
  });
  addPeople(services, [['vp', 'Vera', 'VP']]);
  const ana = new ApiClient(server);
  await ana.call('POST', '/auth/sign-in', {
    json: { email: 'ana@example.com', password: 'a long password' },
  });
  const ws = wf.createWorkspace('Deals', '', { members: { ana: 'owner', vp: 'owner' } });
  const file = await wf.addFile(ws.id, 'Book.xlsx', await makeXlsx({ S: [[1, 2, 3]] }), 'ana');
  const crs = [];
  for (const [addr, input] of [
    ['A1', '10'],
    ['B1', '20'],
  ]) {
    const draft = wf.startDraft(file.id, addr, 'ana');
    await wf.editDraft(draft.id, [{ kind: 'set', sheet: 'S', addr, input }], addr, 'ana');
    const cr = await wf.openChangeRequest(draft.id, addr, '', ['vp'], 'ana');
    wf.review(cr.id, 'approved', '', 'vp', wf.draft(cr.draftId).headVersionId);
    crs.push(cr);
  }
  await wf.merge(crs[0].id, {}, 'vp');
  const cr = wf.cr(crs[1].id);

  // the merge runs out of time once, as on a busy machine, and works after that
  const run = services.engine.run.bind(services.engine);
  let merges = 0;
  vi.spyOn(services.engine, 'run').mockImplementation(((name, args) => {
    if (name === 'merge' && ++merges === 1) return Promise.reject(ranOutOfTime(1));
    return run(name, args);
  }) as EngineWork['run']);
  const page = async (headers: Record<string, string> = {}) =>
    (await ana.call('GET', `/change-requests/${cr.id}`, { headers })).json as {
      mergeRefusal: { kind: string; message: string } | null;
    };
  return { services, server, ana, cr, page, merges: () => merges };
}

describe('the reviewer’s case: a merge that runs out of time once, on a busy machine', () => {
  let opened: Awaited<ReturnType<typeof world>> | undefined;
  afterEach(async () => {
    vi.restoreAllMocks();
    await opened?.server.close();
    await opened?.services.close();
    opened = undefined;
  }, PATIENT_TEST_MS);

  it('is said as running out of time, kept for reads, and worked out on Ask again', async () => {
    opened = await world();
    const { page, merges } = opened;
    const first = await page();
    expect(first.mergeRefusal?.kind).toBe('timed_out');
    expect(first.mergeRefusal?.message).toMatch(/Ask again/);
    // the page asked again by itself pays nothing
    expect((await page()).mergeRefusal?.kind).toBe('timed_out');
    expect(merges()).toBe(1);
    // Ask again works it out, and the page keeps the result
    expect((await page({ 'Cache-Control': 'no-cache' })).mergeRefusal).toBeNull();
    expect(merges()).toBe(2);
    expect((await page()).mergeRefusal).toBeNull();
    expect(merges()).toBe(2);
  });

  it('is worked out again by the merge preview and the merge', async () => {
    opened = await world();
    const { page, ana, cr, services, merges } = opened;
    expect((await page()).mergeRefusal?.kind).toBe('timed_out');
    const preview = await ana.call('POST', `/change-requests/${cr.id}/merge-preview`, {
      json: { resolutions: {} },
    });
    expect(preview.status, JSON.stringify(preview.json)).toBe(200);
    expect(merges()).toBe(2);
    const merged = await ana.call('POST', `/change-requests/${cr.id}/merge`, {
      json: {
        resolutions: {},
        mainVersionId: services.wf.file(cr.fileId).mainVersionId,
        draftVersionId: services.wf.draft(cr.draftId).headVersionId,
      },
    });
    expect(merged.status, JSON.stringify(merged.json)).toBe(200);
    expect(services.wf.cr(cr.id).status).toBe('merged');
  });

  it('merges straight after running out of time, without a preview', async () => {
    opened = await world();
    const { page, ana, cr, services } = opened;
    expect((await page()).mergeRefusal?.kind).toBe('timed_out');
    const merged = await ana.call('POST', `/change-requests/${cr.id}/merge`, {
      json: {
        resolutions: {},
        mainVersionId: services.wf.file(cr.fileId).mainVersionId,
        draftVersionId: services.wf.draft(cr.draftId).headVersionId,
      },
    });
    expect(merged.status, JSON.stringify(merged.json)).toBe(200);
    expect(services.wf.cr(cr.id).status).toBe('merged');
  });
});
