/**
 * Every number a page shows of a comparison is a required field of the
 * contract (the counts of a workbook, of each sheet and of a document, and a
 * merge's stats), and the server passes the engine's on as they are. An
 * engine that left one out, or gave null, has counted otherwise than the
 * contract says: the server must say so loudly, in its log, and never send an
 * answer with the field missing. Response checking is off here, as in
 * production, so nothing but the server itself stands in the way.
 */
import { afterAll, afterEach, beforeAll, describe, expect, it, vi } from 'vitest';
import type { AnyModel, EngineMergeResult, WorkbookDiff } from '../../src/engine';
import { ModelStore } from '../../src/server/work/tasks/context';
import type { MergeKey } from '../../src/server/work/tasks/context';
import { makeXlsx } from '../helpers';
import {
  ApiClient,
  openTestServices,
  shown,
  startTestServer,
  type TestServer,
  type TestServices,
  PATIENT_TEST_MS,
} from './harness';
import { createAccount } from '../../src/server/auth/accounts';

const PASSWORD = 'a long password';

let s: TestServices;
let server: TestServer;
let ana: ApiClient;
let ws: number;
let vpId: string;
let anaId: string;

beforeAll(async () => {
  s = openTestServices();
  server = await startTestServer(s, { checkResponses: false });
  anaId = await createAccount(s.identity, {
    name: 'Ana',
    email: 'ana@example.com',
    role: 'member',
    password: PASSWORD,
  });
  vpId = await createAccount(s.identity, {
    name: 'Vera',
    email: 'vp@example.com',
    role: 'member',
    password: PASSWORD,
  });
  ana = new ApiClient(server);
  await ana.call('POST', '/auth/sign-in', {
    json: { email: 'ana@example.com', password: PASSWORD },
  });
  ws = s.wf.createWorkspace('Deals', '', { members: { [anaId]: 'owner', [vpId]: 'owner' } }).id;
}, PATIENT_TEST_MS);

afterAll(async () => {
  await server.close();
  await s.close();
}, PATIENT_TEST_MS);

afterEach(() => vi.restoreAllMocks());

let n = 0;

/** A workbook with a change request whose draft edits A1, behind a Main that moved (B1). */
async function scene() {
  const { wf } = s;
  const file = await wf.addFile(
    ws,
    `Book ${++n}.xlsx`,
    await makeXlsx({ S: [[1, 2, ++n * 1000]] }),
    anaId,
  );
  const crs = [];
  for (const [addr, input] of [
    ['B1', '20'],
    ['A1', '10'],
  ]) {
    const d = wf.startDraft(file.id, addr, anaId);
    await wf.editDraft(d.id, [{ kind: 'set', sheet: 'S', addr, input }], addr, anaId);
    const cr = await wf.openChangeRequest(d.id, addr, '', [vpId], anaId);
    wf.review(cr.id, 'approved', '', vpId, wf.draft(cr.draftId).headVersionId);
    crs.push(cr);
  }
  await wf.merge(crs[0].id, {}, vpId);
  const cr = wf.cr(crs[1].id);
  const draft = wf.draft(cr.draftId);
  return { file, cr, draft };
}

/** The engine's comparisons of workbooks from now on, with `spoil` done to each. */
function spoilDiffs(spoil: (diff: WorkbookDiff) => void): void {
  const real = ModelStore.prototype.workbookDiff;
  vi.spyOn(ModelStore.prototype, 'workbookDiff').mockImplementation(function (
    this: ModelStore,
    ...args: Parameters<typeof real>
  ) {
    const diff = structuredClone(real.apply(this, args));
    spoil(diff);
    return diff;
  });
}

/** The engine's merges from now on, with `spoil` done to their stats. */
function spoilMerges(spoil: (stats: Record<string, unknown>) => void): void {
  const real = ModelStore.prototype.merged;
  vi.spyOn(ModelStore.prototype, 'merged').mockImplementation(async function (
    this: ModelStore,
    key: MergeKey,
  ): Promise<EngineMergeResult<AnyModel>> {
    const merged = await real.call(this, key);
    const stats = { ...merged.stats } as Record<string, unknown>;
    spoil(stats);
    return { ...merged, stats: stats as Record<string, number> };
  });
}

/** A workbook with a change request whose draft edits A1: compared for the first time after this. */
async function freshRequest() {
  const { wf } = s;
  const file = await wf.addFile(
    ws,
    `Book ${++n}.xlsx`,
    await makeXlsx({ S: [[1, 2, ++n * 1000]] }),
    anaId,
  );
  const d = wf.startDraft(file.id, 'A1', anaId);
  await wf.editDraft(d.id, [{ kind: 'set', sheet: 'S', addr: 'A1', input: '10' }], 'A1', anaId);
  const cr = await wf.openChangeRequest(d.id, 'A1', '', [vpId], anaId);
  return { cr, draft: wf.draft(d.id) };
}

/** Every answer that shows a comparison's counts, and where in it they are. */
async function countsShown(scenes: Awaited<ReturnType<typeof freshRequest>>) {
  const { cr, draft } = scenes;
  const asked: Array<{ what: string; status: number; counts: unknown[]; refusal: unknown }> = [];
  const ask = async (
    what: string,
    url: string,
    pick: (json: never) => unknown[],
    refusal?: (json: never) => unknown,
  ) => {
    const reply = await ana.call('GET', url);
    const json = reply.json as never;
    asked.push({
      what,
      status: reply.status,
      counts: reply.status === 200 ? pick(json) : [],
      refusal: reply.status === 200 && refusal ? refusal(json) : null,
    });
  };
  type Diff = { counts: unknown; sheets?: Array<{ counts: unknown }> };
  await ask(
    'the comparison',
    `/versions/${draft.baseVersionId}/compare/${draft.headVersionId}`,
    (d: Diff) => [d.counts, ...(d.sheets ?? []).map((sheet) => sheet.counts)],
  );
  await ask(
    'the draft',
    `/drafts/${draft.id}`,
    (d: { counts: unknown }) => [d.counts],
    (d: { changesRefusal: unknown }) => d.changesRefusal,
  );
  await ask(
    'the change request',
    `/change-requests/${cr.id}`,
    (d: { counts: unknown }) => [d.counts],
    (d: { changesRefusal: unknown }) => d.changesRefusal,
  );
  await ask(
    'the list of requests',
    `/workspaces/${ws}/change-requests?limit=100`,
    (d: { items: Array<{ id: number; diff: { counts: unknown } }> }) => [
      d.items.find((r) => r.id === cr.id)?.diff.counts,
    ],
    (d: { items: Array<{ id: number; diff: { refusal: unknown } }> }) =>
      d.items.find((r) => r.id === cr.id)?.diff.refusal,
  );
  return asked;
}

/** The lines the server logged as errors since `from`. */
const errorsSince = (from: number): string[] =>
  s.lines
    .slice(from)
    .filter((line) => line.level === 'error')
    .map((line) => JSON.stringify(line));

describe('a count the contract requires, left out by the engine', () => {
  for (const [what, spoil, field] of [
    [
      'the workbook’s edits left out',
      (d: WorkbookDiff) => void delete (d.counts as Partial<WorkbookDiff['counts']>).edits,
      'edits',
    ],
    [
      'the workbook’s changes null',
      (d: WorkbookDiff) => void ((d.counts as unknown as Record<string, unknown>).changes = null),
      'changes',
    ],
    [
      'a sheet’s linesInserted left out',
      (d: WorkbookDiff) =>
        void delete (d.sheets[0].counts as Partial<WorkbookDiff['counts']>).linesInserted,
      'linesInserted',
    ],
  ] as const)
    it(`is never sent missing, and is logged as an error: ${what}`, async () => {
      const at = s.lines.length;
      spoilDiffs(spoil);
      const asked = await countsShown(await freshRequest());
      const partial = asked.filter(
        (a) =>
          a.status === 200 &&
          a.counts.some(
            (counts) =>
              counts !== null &&
              counts !== undefined &&
              typeof (counts as Record<string, unknown>)[field] !== 'number',
          ),
      );
      expect(
        partial.map((a) => a.what),
        'answered with the field missing',
      ).toEqual([]);
      // each answer either failed, or said the changes could not be checked
      for (const a of asked)
        if (a.status === 200)
          expect(
            a.counts.every((c) => c === null) && a.refusal !== null,
            `${a.what}: ${JSON.stringify(a)}`,
          ).toBe(true);
        else expect(a.status, a.what).toBe(500);
      expect(
        errorsSince(at).some((line) => line.includes(field)),
        'logged as an error, naming the field',
      ).toBe(true);
    });
});

describe('a merge stat the contract requires, left out by the engine', () => {
  for (const [what, spoil, field] of [
    ['fromMain left out', (st: Record<string, unknown>) => void delete st.fromMain, 'fromMain'],
    [
      'rowsInserted null',
      (st: Record<string, unknown>) => void (st.rowsInserted = null),
      'rowsInserted',
    ],
  ] as const)
    it(`is never sent missing, and is logged as an error: ${what}`, async () => {
      const { cr, file } = await scene();
      const main = s.wf.file(file.id).mainVersionId;
      const at = s.lines.length;
      spoilMerges(spoil);
      const preview = await ana.call('POST', `/change-requests/${cr.id}/merge-preview`, {
        json: { resolutions: {} },
      });
      if (preview.status === 200) {
        const stats = (preview.json as { stats: Record<string, unknown> | null }).stats;
        expect(stats === null || typeof stats[field] === 'number', JSON.stringify(stats)).toBe(
          true,
        );
      } else expect(preview.status).toBe(500);
      expect(
        errorsSince(at).some((line) => line.includes(field)),
        'logged as an error, naming the field',
      ).toBe(true);
      // the merge itself is not made on numbers it cannot account for
      const merge = await ana.call('POST', `/change-requests/${cr.id}/merge`, {
        json: { resolutions: {}, ...shown.merge(s, cr.id) },
      });
      // held, as for any merged file that could not be checked: nothing written, the request open
      expect(merge.status).toBe(409);
      expect(merge.json).toMatchObject({ reason: 'merge_blocked' });
      expect(s.wf.cr(cr.id).status).toBe('open');
      expect(s.wf.file(file.id).mainVersionId).toBe(main);
    });
});
