/**
 * "Match rows by…" (R3): a workbook's sheet may name the column that says
 * which row is which (an invoice number, a property id), so a comparison
 * matches rows by it rather than by their content. One key per sheet, kept
 * on the file, set by those who may change the file (owners and editors),
 * audited and on the file's activity. Until the engine takes keys (E5), a key
 * picked changes no comparison, so nothing may say it did: summaries are not
 * kept by it, merges do not record it, evidence does not name it, and the
 * evidence says how the engine did match each sheet's rows. A merge keeps the
 * keys its comparison used, and its evidence reads them from there.
 */
import { afterAll, beforeAll, describe, expect, it, vi } from 'vitest';
import { ModelStore } from '../../src/server/work/tasks/context';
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
  it('change no comparison and no stored summary while the engine does not take them', async () => {
    const { file, baseVersionId, headVersionId } = await underReview();
    const blobs = [baseVersionId, headVersionId].map((id) => s.wf.version(id).blob) as [
      string,
      string,
    ];
    const before = await s.wf.diffSummary(baseVersionId, headVersionId);
    expect(s.db.diffSummaries.get(...blobs, DIFF_SUMMARY_VERSION)).toBeDefined();
    // a key picked is kept, but comparisons are made, and summaries kept, without it
    await setKey('ana', file.id, 'Invoices', 1);
    expect(s.db.rowKeys.of(file.id)).toEqual([{ sheet: 'Invoices', column: 1 }]);
    expect(rowKeysInUse(s.db, file.id)).toEqual([]);
    // the list still shows what was stored, never "not compared yet"
    expect(await s.wf.diffSummary(baseVersionId, headVersionId, { wait: false })).toEqual(before);
    // the comparison itself says rows were matched by content
    const diff = await s.wf.compareVersions(baseVersionId, headVersionId);
    const sheets = (
      JSON.parse(new TextDecoder().decode(diff.json)) as {
        sheets: { rowMatching?: { by: string } }[];
      }
    ).sheets;
    expect(sheets.map((x) => x.rowMatching?.by)).toEqual(['content']);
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
    const { file, cr } = await underReview();
    await setKey('ana', file.id, 'Invoices', 1);
    const changed = await whatChanged(cr.id);
    expect(changed.rowKeys).toBeUndefined();
    expect(changed.rowsMatchedByKey).toBeUndefined();
    expect(changed.rowMatching).toEqual([{ sheet: 'Invoices', by: 'content', uncertainRows: 0 }]);
  });

  it('are named by the evidence as the comparison reports them, column and header, once it does', async () => {
    const { cr } = await underReview();
    // today's engine never matches by a key: what one that does (E5) would report, put in its diff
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
          rowMatching: { by: 'key', uncertain: [], column: 1, header: 'Invoice' } as never,
        })),
      };
    });
    try {
      // a comparison not kept from before: the evidence's own
      (s.wf.results as unknown as { cache: { clear(): void } }).cache.clear();
      expect(await whatChanged(cr.id)).toMatchObject({
        rowsMatchedByKey: [{ sheet: 'Invoices', column: 1, header: 'Invoice' }],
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
    // a merge recorded before it was kept says nothing of it
    sql().run('UPDATE merges SET row_matching = NULL WHERE cr_id = ?', cr.id);
    expect((await whatChanged(cr.id)).rowMatching).toBeUndefined();
    await setKey('ana', file.id, 'Invoices', 2);
    expect((await whatChanged(cr.id)).rowsMatchedByKey).toBeUndefined();
    // a merge whose comparison matched by a key (once the engine takes them) keeps what it said,
    // whatever the file says after, and the pack never names the setting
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
      };
    }
  ).whatChanged;
}
