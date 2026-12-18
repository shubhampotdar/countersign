/**
 * "Match rows by…" (R3): a workbook's sheet may name the column that says
 * which row is which (an invoice number, a property id), so a comparison
 * matches rows by it rather than by their content. One key per sheet, kept
 * on the file, set by those who may change the file (owners and editors),
 * audited and on the file's activity. Every comparison of the file's versions
 * is made with its keys (E5): summaries are kept by them, merges match rows by
 * them, and the evidence says how the engine matched each sheet's rows, the key
 * column it used and whether the person chose it, and a chosen column it could
 * not use, and why. A merge keeps how its comparison matched rows, and its
 * evidence reads that from there.
 */
import { afterAll, beforeAll, describe, expect, it, vi } from 'vitest';
import { ModelStore } from '../../src/server/work/tasks/context';
import { engineFor } from '../../src/engine';
import { MAX_ROW_KEYS } from '../../src/shared/api/files';
import type { Connection } from '../../src/server/db/connection';
import {
  DIFF_SUMMARY_VERSION,
  rowKeysInUse,
  summaryVersion,
} from '../../src/server/workflow/comparisons';
import { makeXlsx } from '../helpers';
import {
  ApiClient,
  openTestServices,
  PATIENT_TEST_MS,
  startTestServer,
  type TestServer,
  type TestServices,
} from './harness';

let s: TestServices;
let server: TestServer;
const as: Record<string, ApiClient> = {};
let ws = 0;

beforeAll(async () => {
  s = openTestServices();
  server = await startTestServer(s);
  const hash = await s.identity.passwords.hash('a long password');
  for (const id of ['ana', 'ed', 'vic']) {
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
  ws = s.wf.createWorkspace('Deals', '', {
    requireChecks: false,
    members: { ana: 'owner', ed: 'editor', vic: 'viewer' },
  }).id;
}, PATIENT_TEST_MS);

afterAll(async () => {
  await server.close();
  s.close();
}, PATIENT_TEST_MS);

let n = 0;
const workbook = async () =>
  s.wf.addFile(
    ws,
    `Book ${++n}.xlsx`,
    await makeXlsx({
      Invoices: [
        ['Invoice', 'Amount'],
        ['A-1', ++n],
      ],
    }),
    'ana',
  );

type RowKeys = { rowKeys: { sheet: string; column: number }[] };
const keysOf = async (who: string, fileId: number) =>
  as[who].call('GET', `/files/${fileId}/row-keys`);
const setKey = (who: string, fileId: number, sheet: string, column: number | null) =>
  as[who].call('PUT', `/files/${fileId}/row-keys`, { json: { sheet, column } });

describe('a file’s row keys', () => {
  it('starts with none, and keeps one per sheet, whatever its case, until cleared', async () => {
    const file = await workbook();
    expect((await keysOf('ana', file.id)).json).toEqual({ rowKeys: [] });
    const set = await setKey('ed', file.id, 'Invoices', 1);
    expect(set.status, JSON.stringify(set.json)).toBe(200);
    expect(set.json).toEqual({ rowKeys: [{ sheet: 'Invoices', column: 1 }] });
    await setKey('ed', file.id, 'Rent roll', 3);
    // the same sheet in other letters is the same sheet (as in Excel): its key, renamed as given
    const again = await setKey('ana', file.id, 'INVOICES', 2);
    expect((again.json as RowKeys).rowKeys).toEqual([
      { sheet: 'INVOICES', column: 2 },
      { sheet: 'Rent roll', column: 3 },
    ]);
    // a viewer may read them
    expect((await keysOf('vic', file.id)).json).toEqual(again.json);
    // null clears that sheet's key alone
    const cleared = await setKey('ana', file.id, 'invoices', null);
    expect(cleared.json).toEqual({ rowKeys: [{ sheet: 'Rent roll', column: 3 }] });
  });

  it('is set by owners and editors only', async () => {
    const file = await workbook();
    const refused = await setKey('vic', file.id, 'Invoices', 1);
    expect(refused.status).toBe(403);
    expect((await keysOf('ana', file.id)).json).toEqual({ rowKeys: [] });
  });

  it('refuses a column or sheet no workbook can have, a document, and more keys than sheets', async () => {
    const file = await workbook();
    for (const [sheet, column] of [
      ['Invoices', 0],
      ['Invoices', 16_385],
      ['Invoices', 1.5],
      ['', 1],
      ['x'.repeat(32), 1],
    ] as const) {
      const refused = await setKey('ana', file.id, sheet, column);
      expect(refused.status, `${sheet}:${column}`).toBe(400);
    }
    const doc = await s.wf.addFile(
      ws,
      `Lease ${++n}.docx`,
      Buffer.from(
        (await import('node:fs')).readFileSync('examples/Office Lease - as sent to tenant.docx'),
      ),
      'ana',
    );
    const notAWorkbook = await setKey('ana', doc.id, 'Sheet1', 1);
    expect(notAWorkbook.status).toBe(400);
    expect(JSON.stringify(notAWorkbook.json)).toMatch(/workbook/);
    // as many keys as a workbook may have sheets
    for (let i = 0; i < MAX_ROW_KEYS; i++) s.wf.setRowKey(file.id, `S${i}`, 1, 'ana');
    const tooMany = await setKey('ana', file.id, 'One more', 1);
    expect(tooMany.status).toBe(400);
    // changing one already kept is not one more
    expect((await setKey('ana', file.id, 'S0', 2)).status).toBe(200);
  });

  it('is audited, and on the file’s activity', async () => {
    const file = await workbook();
    await setKey('ed', file.id, 'Invoices', 1);
    await setKey('ed', file.id, 'Invoices', null);
    const audited = s.db.audit
      .newest({ action: 'workspace-settings-changed' }, 50)
      .filter((e) => e.workspaceId === ws)
      .map((e) => JSON.parse(e.detail) as Record<string, unknown>);
    expect(audited).toContainEqual({ file: file.name, sheet: 'Invoices', rowKeyColumn: 1 });
    expect(audited).toContainEqual({ file: file.name, sheet: 'Invoices', rowKeyColumn: null });
    const read = await as.ana.call('GET', `/files/${file.id}`);
    expect(read.status, JSON.stringify(read.json).slice(0, 300)).toBe(200);
    const page = read.json as {
      activity: { type: string; data: Record<string, unknown> }[];
    };
    expect(page.activity.filter((e) => e.type === 'file.row_key').map((e) => e.data)).toEqual(
      expect.arrayContaining([
        { sheet: 'Invoices', column: 1, previousColumn: null },
        { sheet: 'Invoices', column: null, previousColumn: 1 },
      ]),
    );
  });
});

/** a change request on a new workbook */
/**
 * A workbook of three invoices whose draft lists them in another order with new amounts: matched
 * by content the rows are read as inserted and deleted, by the Invoice column as the same records
 * (`amounts`: the earlier version's, which may repeat).
 */
async function ledgerUnderReview(amounts: [number, number, number] = [10, 20, 30]) {
  const file = await s.wf.addFile(
    ws,
    `Ledger ${++n}.xlsx`,
    await makeXlsx({
      Invoices: [
        ['Invoice', 'Amount'],
        ['A-1', amounts[0]],
        ['A-2', amounts[1]],
        ['A-3', amounts[2]],
      ],
    }),
    'ana',
  );
  const draft = s.wf.startDraft(file.id, 'd', 'ana');
  const cells: Array<[string, string]> = [
    ['A2', 'A-3'],
    ['B2', '31'],
    ['A3', 'A-1'],
    ['B3', '11'],
    ['A4', 'A-2'],
    ['B4', '21'],
  ];
  await s.wf.editDraft(
    draft.id,
    cells.map(([addr, input]) => ({ kind: 'set' as const, sheet: 'Invoices', addr, input })),
    'v',
    'ana',
  );
  const cr = await s.wf.openChangeRequest(draft.id, 'r', '', [], 'ana');
  const { baseVersionId, headVersionId } = s.wf.draft(draft.id);
  return { file, cr, baseVersionId, headVersionId };
}

/** How a comparison of two versions says each sheet's rows were matched. */
async function matchingOf(fromId: number, toId: number) {
  const diff = await s.wf.compareVersions(fromId, toId);
  return (
    JSON.parse(new TextDecoder().decode(diff.json)) as {
      sheets: { rowMatching?: { by: string; key?: unknown; keyNotUsed?: unknown } }[];
    }
  ).sheets.map((x) => x.rowMatching);
}

async function underReview() {
  const file = await workbook();
  const draft = s.wf.startDraft(file.id, 'd', 'ana');
  await s.wf.editDraft(
    draft.id,
    [{ kind: 'set', sheet: 'Invoices', addr: 'B2', input: '99' }],
    'v',
    'ana',
  );
  const cr = await s.wf.openChangeRequest(draft.id, 'r', '', [], 'ana');
  const { baseVersionId, headVersionId } = s.wf.draft(draft.id);
  return { file, cr, baseVersionId, headVersionId };
}

describe('what the row keys change', () => {
  it('change the comparison, and the summary it is kept by, once one is set', async () => {
    const { file, baseVersionId, headVersionId } = await ledgerUnderReview();
    const blobs = [baseVersionId, headVersionId].map((id) => s.wf.version(id).blob) as [
      string,
      string,
    ];
    const before = await s.wf.diffSummary(baseVersionId, headVersionId);
    expect(s.db.diffSummaries.get(...blobs, DIFF_SUMMARY_VERSION)).toBeDefined();
    expect((await matchingOf(baseVersionId, headVersionId))[0]?.by).toBe('content');
    // a key picked is used by every comparison of the file from then on
    await setKey('ana', file.id, 'invoices', 1);
    const keys = [{ sheet: 'invoices', column: 1 }];
    expect(rowKeysInUse(s.db, file.id)).toEqual(keys);
    // the list shows the count made without it as an earlier one until compared again
    expect(await s.wf.diffSummary(baseVersionId, headVersionId, { wait: false })).toMatchObject({
      counts: before.counts,
      earlier: true,
    });
    expect((await matchingOf(baseVersionId, headVersionId))[0]).toMatchObject({
      by: 'key',
      key: { column: 1, header: 'Invoice', named: true },
    });
    // the summary is kept by the keys it was made with, beside the one made without
    await s.wf.diffSummary(baseVersionId, headVersionId);
    expect(s.db.diffSummaries.get(...blobs, summaryVersion(keys))).toBeDefined();
    expect(s.db.diffSummaries.get(...blobs, DIFF_SUMMARY_VERSION)).toBeDefined();
    // cleared, comparisons match rows as before, and the summary kept without keys serves again
    await setKey('ana', file.id, 'Invoices', null);
    expect(await s.wf.diffSummary(baseVersionId, headVersionId, { wait: false })).toEqual(before);
    expect((await matchingOf(baseVersionId, headVersionId))[0]?.by).toBe('content');
  });

  it('leave a list showing the earlier count, said to be earlier, until compared again', async () => {
    const { baseVersionId, headVersionId } = await underReview();
    const counted = await s.wf.diffSummary(baseVersionId, headVersionId);
    // the comparison changed since (keys taken, or its counting): the stored count is an earlier one
    const [a, b] = [baseVersionId, headVersionId].map((id) => s.wf.version(id).blob);
    sql().run(
      'UPDATE diff_summaries SET engine = ? WHERE a_blob = ? AND b_blob = ?',
      'diff-0',
      a,
      b,
    );
    (s.wf.results as unknown as { cache: { clear(): void } }).cache.clear();
    const listed = await s.wf.diffSummary(baseVersionId, headVersionId, { wait: false });
    expect(listed).toMatchObject({
      counts: counted.counts,
      summary: counted.summary,
      earlier: true,
      refusal: { kind: 'not_checked' },
    });
    expect(listed.refusal?.message).toMatch(/compare/i);
    // compared again, it is today's
    await s.wf.diffSummary(baseVersionId, headVersionId);
    expect(await s.wf.diffSummary(baseVersionId, headVersionId, { wait: false })).toEqual(counted);
  });

  it('leave a count stored by an older engine, in a shape the contract no longer has, uncounted', async () => {
    const { baseVersionId, headVersionId } = await underReview();
    const counted = await s.wf.diffSummary(baseVersionId, headVersionId);
    const [a, b] = [baseVersionId, headVersionId].map((id) => s.wf.version(id).blob);
    // what diff-5 stored: counts without edits, items or lines
    const old: Record<string, unknown> = { ...counted.counts };
    for (const key of [
      'edits',
      'linesInserted',
      'linesDeleted',
      'rowsAdded',
      'colsAdded',
      'alsoDifferent',
      'items',
    ])
      delete old[key];
    sql().run('DELETE FROM diff_summaries WHERE a_blob = ? AND b_blob = ?', a, b);
    sql().run(
      'INSERT INTO diff_summaries (a_blob, b_blob, engine, counts, summary) VALUES (?,?,?,?,?)',
      a,
      b,
      'diff-5',
      JSON.stringify(old),
      'old summary',
    );
    (s.wf.results as unknown as { cache: { clear(): void } }).cache.clear();
    const listed = await s.wf.diffSummary(baseVersionId, headVersionId, { wait: false });
    expect(listed).toMatchObject({ counts: null, refusal: { kind: 'not_checked' } });
    expect(listed.earlier).toBeUndefined();
    // the list answers as its contract says (responses are checked here)
    const reply = await as.ana.call('GET', `/workspaces/${ws}/change-requests`);
    expect(reply.status, JSON.stringify(reply.json).slice(0, 300)).toBe(200);
  });

  it('are kept by, once the engine takes them, in any letters and order', () => {
    expect(summaryVersion([])).toBe(DIFF_SUMMARY_VERSION);
    const keyed = summaryVersion([{ sheet: 'Invoices', column: 1 }]);
    expect(keyed.startsWith(`${DIFF_SUMMARY_VERSION}+`)).toBe(true);
    expect(summaryVersion([{ sheet: 'Invoices', column: 2 }])).not.toBe(keyed);
    expect(
      summaryVersion([
        { sheet: 'A', column: 1 },
        { sheet: 'b', column: 2 },
      ]),
    ).toBe(
      summaryVersion([
        { sheet: 'B', column: 2 },
        { sheet: 'a', column: 1 },
      ]),
    );
  });

  it('are not named by the evidence when the comparison did not use them; it says how rows were matched', async () => {
    const { cr } = await ledgerUnderReview();
    const changed = await whatChanged(cr.id);
    expect(changed.rowKeys).toBeUndefined();
    expect(changed.rowsMatchedByKey).toBeUndefined();
    expect(changed.rowMatching).toEqual([{ sheet: 'Invoices', by: 'content', uncertainRows: 0 }]);
  });

  it('are named by the evidence as the comparison used them: column, header, and chosen', async () => {
    const { file, cr } = await ledgerUnderReview();
    await setKey('ana', file.id, 'Invoices', 1);
    expect(await whatChanged(cr.id)).toMatchObject({
      rowsMatchedByKey: [{ sheet: 'Invoices', column: 1, header: 'Invoice', named: true }],
      rowMatching: [{ sheet: 'Invoices', by: 'key', uncertainRows: 0 }],
    });
  });

  it('say of a chosen column that cannot match the rows why not, and match them by content', async () => {
    // an amount appears twice: no column of amounts can say which row is which
    const { file, cr } = await ledgerUnderReview([10, 10, 30]);
    await setKey('ana', file.id, 'Invoices', 2);
    const changed = await whatChanged(cr.id);
    expect(changed.rowsMatchedByKey).toBeUndefined();
    expect(changed.rowMatching).toEqual([{ sheet: 'Invoices', by: 'content', uncertainRows: 0 }]);
    expect(changed.notices).toContain(
      'Rows of “Invoices” were matched by what they hold, not by column B (“Amount”) as chosen: a value appears in it more than once.',
    );
  });

  it('say of a chosen column none of whose values is in both versions that it matched nothing', async () => {
    // every amount changed: the Amount column pairs no row of one version with one of the other
    const { file, cr } = await ledgerUnderReview();
    await setKey('ana', file.id, 'Invoices', 2);
    const changed = await whatChanged(cr.id);
    expect(changed.rowsMatchedByKey).toBeUndefined();
    expect(changed.notices).toContain(
      'Rows of “Invoices” were matched by what they hold, not by column B (“Amount”) as chosen: no value in it is in both versions.',
    );
  });

  it('are named by the evidence as the comparison reports them, a column it found itself too', async () => {
    const { cr } = await underReview();
    // what the engine reports of a key column it found itself, put in its diff
    const diff = ModelStore.prototype.workbookDiff;
    const spy = vi.spyOn(ModelStore.prototype, 'workbookDiff').mockImplementation(function (
      this: ModelStore,
      a,
      b,
    ) {
      const found = diff.call(this, a, b);
      return {
        ...found,
        sheets: found.sheets.map((sheet) => ({
          ...sheet,
          rowMatching: {
            by: 'key' as const,
            uncertain: [],
            key: { column: 1, header: 'Invoice', named: false },
            keyable: [],
            keyNotUsed: null,
          },
        })),
      };
    });
    try {
      // a comparison not kept from before: the evidence's own
      (s.wf.results as unknown as { cache: { clear(): void } }).cache.clear();
      expect(await whatChanged(cr.id)).toMatchObject({
        rowsMatchedByKey: [{ sheet: 'Invoices', column: 1, header: 'Invoice', named: false }],
        rowMatching: [{ sheet: 'Invoices', by: 'key', uncertainRows: 0 }],
      });
    } finally {
      spy.mockRestore();
    }
  });

  it('are read by a merged request’s evidence from its merge, never from the file as it is now', async () => {
    const { file, cr, headVersionId } = await underReview();
    await s.wf.review(cr.id, 'approved', '', 'ed', headVersionId);
    await s.wf.merge(cr.id, {}, 'ana');
    // merged with no key in use: its comparison matched by content, and the merge records none
    expect(s.db.merges.succeeded(cr.id)?.rowsMatchedByKey).toBeNull();
    // how it matched rows is recorded with it, and the evidence reads that, never a new comparison
    const recordedMatching = [{ sheet: 'Invoices', by: 'content', uncertainRows: 0 }];
    expect(JSON.parse(s.db.merges.succeeded(cr.id)?.rowMatching ?? 'null')).toEqual(
      recordedMatching,
    );
    expect((await whatChanged(cr.id)).rowMatching).toEqual(recordedMatching);
    const said = [{ sheet: 'Invoices', by: 'key', uncertainRows: 0 }];
    sql().run('UPDATE merges SET row_matching = ? WHERE cr_id = ?', JSON.stringify(said), cr.id);
    expect((await whatChanged(cr.id)).rowMatching).toEqual(said);
    // a merge recorded before it was kept was matched by content, as every merge then was: its
    // evidence says so, sheet by sheet, from the first read on, and keeps it with the merge
    sql().run('UPDATE merges SET row_matching = NULL WHERE cr_id = ?', cr.id);
    const later = ModelStore.prototype.workbookDiff;
    const keyed = vi.spyOn(ModelStore.prototype, 'workbookDiff').mockImplementation(function (
      this: ModelStore,
      a,
      b,
    ) {
      const found = later.call(this, a, b);
      return {
        ...found,
        sheets: found.sheets.map((sheet) => ({
          ...sheet,
          rowMatching: {
            by: 'key' as const,
            uncertain: [],
            key: { column: 1, header: 'Invoice', named: true },
            keyable: [],
            keyNotUsed: null,
          },
        })),
      };
    });
    try {
      (s.wf.results as unknown as { cache: { clear(): void } }).cache.clear();
      expect((await whatChanged(cr.id)).rowMatching).toEqual(recordedMatching);
    } finally {
      keyed.mockRestore();
    }
    expect(JSON.parse(s.db.merges.succeeded(cr.id)?.rowMatching ?? 'null')).toEqual(
      recordedMatching,
    );
    await setKey('ana', file.id, 'Invoices', 2);
    expect((await whatChanged(cr.id)).rowsMatchedByKey).toBeUndefined();
    // a merge whose comparison matched by a key keeps what it said, whatever the file says after,
    // and the pack never names the setting
    const recorded = [{ sheet: 'Invoices', column: 1, header: 'Invoice' }];
    sql().run(
      'UPDATE merges SET rows_matched_by_key = ? WHERE cr_id = ?',
      JSON.stringify(recorded),
      cr.id,
    );
    expect(await whatChanged(cr.id)).toMatchObject({ rowsMatchedByKey: recorded });
    await setKey('ana', file.id, 'Invoices', null);
    const after = await whatChanged(cr.id);
    expect(after.rowsMatchedByKey).toEqual(recorded);
    expect(after.rowKeys).toBeUndefined();
  });
});

/** The engine refusing to work out row matching on its own, as a task apart from the merge. */
function noSeparateMatching() {
  const run = s.wf.engine.run.bind(s.wf.engine);
  return vi
    .spyOn(s.wf.engine, 'run')
    .mockImplementation((name, args) =>
      name === 'rowMatching'
        ? Promise.reject(new Error('not worked out'))
        : run(name, args as never),
    );
}

describe('the tasks comparing a file’s versions', () => {
  it('are each given the file’s keys, and a merge records the key it matched rows by', async () => {
    const first = await ledgerUnderReview();
    const { file } = first;
    await setKey('ana', file.id, 'Invoices', 1);
    await s.wf.addKeyOutput(file.id, { label: 'Last', sheet: 'Invoices', r: 3, c: 1 }, 'ana');
    const keys = [{ sheet: 'Invoices', column: 1 }];
    const run = s.wf.engine.run.bind(s.wf.engine);
    // every run of each task, with the keys it was given
    const given = new Map<string, unknown[]>();
    const spy = vi.spyOn(s.wf.engine, 'run').mockImplementation((name, args) => {
      given.set(name, [...(given.get(name) ?? []), (args as { rowKeys?: unknown }).rowKeys]);
      return run(name, args as never);
    });
    try {
      // Main moves under the first request: a second, merged first
      const draft = s.wf.startDraft(file.id, 'd2', 'ana');
      await s.wf.editDraft(
        draft.id,
        [{ kind: 'set', sheet: 'Invoices', addr: 'D1', input: 'Checked' }],
        'v',
        'ana',
      );
      const second = await s.wf.openChangeRequest(draft.id, 'r2', '', [], 'ana');
      await s.wf.review(second.id, 'approved', '', 'ed', s.wf.draft(draft.id).headVersionId);
      await s.wf.merge(second.id, {}, 'ana');
      const a = s.wf.version(first.baseVersionId);
      const b = s.wf.version(first.headVersionId);
      await s.wf.mapAnchorToVersion('xlsx', a.id, b.id, {
        sheet: 'Invoices',
        addr: 'B2',
        r: 2,
        c: 2,
      });
      await s.wf.blame(file.id, { sheet: 'Invoices', addr: 'B2', r: 2, c: 2 });
      const traced = await as.ana.call(
        'GET',
        `/versions/${a.id}/trace/${b.id}?side=new&sheet=Invoices&r=2&c=2`,
      );
      expect(traced.status).toBe(200);
      const found = await as.ana.call(
        'GET',
        `/versions/${a.id}/compare/${b.id}/find?sheet=Invoices&q=A-1`,
      );
      expect(found.status).toBe(200);
      await whatChanged(first.cr.id);
      await s.wf.interactions(first.cr.id);
      const merged = await as.ana.call('POST', `/change-requests/${first.cr.id}/merged-diff`, {
        json: {},
      });
      expect(merged.status).toBe(200);
      // a copy of the file sent back is compared with the version it came from
      const copy = await makeXlsx({
        Invoices: [
          ['Invoice', 'Amount'],
          ['A-2', 22],
          ['A-1', 12],
          ['A-3', 32],
        ],
      });
      await s.wf.placeCopy(file.id, copy, 'Ledger.xlsx', 'ana');
      await s.wf.review(first.cr.id, 'approved', '', 'ed', first.headVersionId);
      await s.wf.merge(first.cr.id, {}, 'ana');
    } finally {
      spy.mockRestore();
    }
    const tasks = [
      'diff',
      'evidenceChanges',
      'mapAnchor',
      'blame',
      'merge',
      'selfCheck',
      'writeMerge',
      'traceCell',
      'findInComparison',
      'outputImpact',
      'interactions',
      'mergedDiff',
      'outputPositions',
    ];
    for (const name of tasks) {
      expect(given.get(name)?.length, name).toBeGreaterThan(0);
      for (const keysGiven of given.get(name) ?? [])
        expect([name, keysGiven]).toEqual([name, keys]);
    }
    expect(JSON.parse(s.db.merges.succeeded(first.cr.id)?.rowsMatchedByKey ?? 'null')).toEqual([
      { sheet: 'Invoices', column: 1, header: 'Invoice', named: true },
    ]);
  });

  it('merge by the key: Main’s edit to a record the draft moved is that cell’s conflict', async () => {
    const { file, cr } = await ledgerUnderReview();
    // Main changes invoice A-3's amount, which the draft moved to the top and changed too
    const draft = s.wf.startDraft(file.id, 'd2', 'ana');
    await s.wf.editDraft(
      draft.id,
      [{ kind: 'set', sheet: 'Invoices', addr: 'B4', input: '32' }],
      'v',
      'ana',
    );
    const other = await s.wf.openChangeRequest(draft.id, 'r2', '', [], 'ana');
    await s.wf.review(other.id, 'approved', '', 'ed', s.wf.draft(draft.id).headVersionId);
    await s.wf.merge(other.id, {}, 'ana');
    // matched by content, the draft deleted A-3's row and inserted another
    const unkeyed = await s.wf.computeMerge(cr.id);
    expect(unkeyed.conflicts.map((c) => c.kind)).toEqual(['row-delete-edit']);
    await setKey('ana', file.id, 'Invoices', 1);
    const keyed = await s.wf.computeMerge(cr.id);
    expect(keyed.key?.rowKeys).toEqual([{ sheet: 'Invoices', column: 1 }]);
    expect(keyed.conflicts.map((c) => [c.kind, c.label])).toEqual([['cell', 'A-3 · Amount']]);
  });

  it('are given to the checks a merge runs, which compare Main with the merged file', async () => {
    const { file, cr, headVersionId } = await ledgerUnderReview();
    await setKey('ana', file.id, 'Invoices', 1);
    // Main moves, so the merge is worked out and checked
    const draft = s.wf.startDraft(file.id, 'd2', 'ana');
    await s.wf.editDraft(
      draft.id,
      [{ kind: 'set', sheet: 'Invoices', addr: 'D1', input: 'Checked' }],
      'v',
      'ana',
    );
    const other = await s.wf.openChangeRequest(draft.id, 'r2', '', [], 'ana');
    await s.wf.review(other.id, 'approved', '', 'ed', s.wf.draft(draft.id).headVersionId);
    await s.wf.merge(other.id, {}, 'ana');
    const xlsx = engineFor('xlsx');
    const diff = xlsx.diff.bind(xlsx);
    const options: unknown[] = [];
    const spy = vi.spyOn(xlsx, 'diff').mockImplementation((a, b, given) => {
      options.push(given);
      return diff(a, b, given);
    });
    try {
      // worked out here, not kept from a page read before
      (s.wf.results as unknown as { cache: { clear(): void } }).cache.clear();
      await s.wf.review(cr.id, 'approved', '', 'ed', headVersionId);
      await s.wf.merge(cr.id, {}, 'ana');
    } finally {
      spy.mockRestore();
    }
    expect(options.length).toBeGreaterThan(0);
    for (const given of options)
      expect(given).toEqual({ rowKeys: [{ sheet: 'Invoices', column: 1 }] });
  });

  it('put edits on a version that moved the records by the key, as a preview and a save', async () => {
    const { file, cr, baseVersionId, headVersionId } = await ledgerUnderReview();
    const draftId = cr.draftId;
    // invoice A-3's amount, edited on the version before the draft moved it to the top
    const rebase = {
      editedOn: baseVersionId,
      onto: headVersionId,
      edits: [{ kind: 'set' as const, sheet: 'Invoices', addr: 'B4', input: '32' }],
      blocks: [],
      resolutions: {},
    };
    const unkeyed = await s.wf.previewRebase(draftId, rebase);
    expect(unkeyed.conflicts.map((c) => c.kind)).toEqual(['row-delete-edit']);
    await setKey('ana', file.id, 'Invoices', 1);
    const keyed = await s.wf.previewRebase(draftId, rebase);
    expect(keyed.conflicts.map((c) => [c.kind, c.label])).toEqual([['cell', 'A-3 · Amount']]);
    // saved with the edit chosen, the record keeps its place and takes the edit
    const id = keyed.conflicts[0]?.id ?? '';
    const saved = await s.wf.rebaseDraft(
      draftId,
      { ...rebase, resolutions: { [id]: 'branch' } },
      'edit on a newer version',
      'ana',
    );
    const window = await s.wf.sheetWindow('xlsx', saved.blob, {
      sheet: 'Invoices',
      row: 1,
      rows: 4,
      col: 1,
      cols: 2,
    });
    expect(JSON.stringify(window)).toContain('32');
  });

  it('share the worker’s files and counts, and keep comparisons made by other keys apart', async () => {
    const store = (s.wf.engine as unknown as { ctx?: { models: ModelStore } }).ctx?.models;
    if (!store) throw new Error('the test services run tasks inline');
    expect(store.keyed([])).toBe(store);
    const keyed = store.keyed([{ sheet: 'Invoices', column: 1 }]);
    const parses = store.parses;
    const ledger = await makeXlsx({
      Invoices: [
        ['Invoice', 'Amount'],
        ['A-1', 1],
        ['A-2', 2],
      ],
    });
    const reordered = await makeXlsx({
      Invoices: [
        ['Invoice', 'Amount'],
        ['A-2', 3],
        ['A-1', 4],
      ],
    });
    const [a, b] = await Promise.all([
      s.blobs.put(ledger).then((blob) => keyed.model('xlsx', blob)),
      s.blobs.put(reordered).then((blob) => keyed.model('xlsx', blob)),
    ]);
    expect(store.parses).toBe(parses + 2);
    expect(keyed.workbookDiff(a, b).sheets[0]?.rowMatching?.by).toBe('key');
    expect(store.workbookDiff(a, b).sheets[0]?.rowMatching?.by).toBe('content');
    expect(keyed.workbookDiff(a, b)).toBe(
      store.workbookDiff(a, b, [{ sheet: 'invoices', column: 1 }]),
    );
  });
});

describe('how a merge matched rows', () => {
  it('is worked out by the merge itself, so no merge is recorded without it', async () => {
    const first = await underReview();
    await s.wf.review(first.cr.id, 'approved', '', 'ed', first.headVersionId);
    // a second request on the same file, merged first, moves Main
    const draft = s.wf.startDraft(first.file.id, 'd2', 'ana');
    await s.wf.editDraft(
      draft.id,
      [{ kind: 'set', sheet: 'Invoices', addr: 'B3', input: '7' }],
      'v',
      'ana',
    );
    const second = await s.wf.openChangeRequest(draft.id, 'r2', '', [], 'ana');
    await s.wf.review(second.id, 'approved', '', 'ed', s.wf.draft(draft.id).headVersionId);
    // with Main as the draft started (the reviewed file is copied), a merge that cannot work out
    // how rows were matched is not made
    const refusing = noSeparateMatching();
    try {
      await expect(s.wf.merge(second.id, {}, 'ana')).rejects.toThrow();
    } finally {
      refusing.mockRestore();
      // a failure is remembered a while, so nobody asks again at once: here, ask again now
      (s.wf.results as unknown as { failed: Map<string, unknown> }).failed.clear();
    }
    expect(s.db.merges.succeeded(second.id)).toBeUndefined();
    await s.wf.merge(second.id, {}, 'ana');
    // with Main moved, writing the merge works it out, needing nothing apart
    const apart = noSeparateMatching();
    try {
      await s.wf.merge(first.cr.id, {}, 'ana');
    } finally {
      apart.mockRestore();
    }
    expect(JSON.parse(s.db.merges.succeeded(first.cr.id)?.rowMatching ?? 'null')).toEqual([
      { sheet: 'Invoices', by: 'content', uncertainRows: 0 },
    ]);
  });
});

const sql = (): Connection => (s.db as unknown as { sql: Connection }).sql;

/** The evidence pack's "what changed", as its owner reads it. */
async function whatChanged(crId: number) {
  const reply = await as.ana.call('GET', `/change-requests/${crId}/evidence`);
  expect(reply.status, JSON.stringify(reply.json).slice(0, 300)).toBe(200);
  return (
    reply.json as {
      whatChanged: {
        rowKeys?: unknown;
        rowsMatchedByKey?: unknown;
        rowMatching?: unknown;
        notices: string[];
      };
    }
  ).whatChanged;
}
