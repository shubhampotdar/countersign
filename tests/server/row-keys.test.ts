/**
 * "Match rows by…" (R3): a workbook's sheet may name the column that says
 * which row is which (an invoice number, a property id), so a comparison
 * matches rows by it rather than by their content. One key per sheet, kept
 * on the file, set by those who may change the file (owners and editors),
 * audited and on the file's activity, and named in each evidence pack. The
 * stored summaries of a comparison are kept by the keys too, so counts made
 * with other keys are never shown.
 */
import { afterAll, beforeAll, describe, expect, it } from 'vitest';
import { MAX_ROW_KEYS } from '../../src/shared/api/files';
import { DIFF_SUMMARY_VERSION, summaryVersion } from '../../src/server/workflow/comparisons';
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
  it('keeps the stored summaries of a comparison by the keys it was made with', async () => {
    const { file, baseVersionId, headVersionId } = await underReview();
    const blobs = [baseVersionId, headVersionId].map((id) => s.wf.version(id).blob) as [
      string,
      string,
    ];
    expect(summaryVersion([])).toBe(DIFF_SUMMARY_VERSION);
    await s.wf.diffSummary(baseVersionId, headVersionId);
    expect(s.db.diffSummaries.get(...blobs, DIFF_SUMMARY_VERSION)).toBeDefined();
    // with a key, what was stored without one is not what is shown
    s.wf.setRowKey(file.id, 'Invoices', 1, 'ana');
    const keyed = summaryVersion(s.db.rowKeys.of(file.id));
    expect(keyed).not.toBe(DIFF_SUMMARY_VERSION);
    expect(keyed.startsWith(`${DIFF_SUMMARY_VERSION}+`)).toBe(true);
    s.db.diffSummaries.put({
      aBlob: blobs[0],
      bBlob: blobs[1],
      engine: keyed,
      counts: JSON.stringify({ items: 0, changes: 0 }),
      summary: 'counted by the key',
    });
    expect((await s.wf.diffSummary(baseVersionId, headVersionId)).summary).toBe(
      'counted by the key',
    );
    // another key is another count; none again is the first
    s.wf.setRowKey(file.id, 'Invoices', 2, 'ana');
    expect(summaryVersion(s.db.rowKeys.of(file.id))).not.toBe(keyed);
    expect((await s.wf.diffSummary(baseVersionId, headVersionId)).summary).not.toBe(
      'counted by the key',
    );
    s.wf.setRowKey(file.id, 'Invoices', null, 'ana');
    expect(summaryVersion(s.db.rowKeys.of(file.id))).toBe(DIFF_SUMMARY_VERSION);
    // the same keys in other letters or order are the same keys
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

  it('names the keys in the evidence, and none when there are none', async () => {
    const { file, cr } = await underReview();
    const evidence = async () =>
      (
        (await as.ana.call('GET', `/change-requests/${cr.id}/evidence`)).json as {
          whatChanged: { rowKeys?: unknown };
        }
      ).whatChanged;
    expect((await evidence()).rowKeys).toBeUndefined();
    await setKey('ana', file.id, 'Invoices', 1);
    expect((await evidence()).rowKeys).toEqual([{ sheet: 'Invoices', column: 1 }]);
  });
});
