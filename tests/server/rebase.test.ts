/**
 * Edits made on one version of a draft, put on a newer one: a three-way merge (the version they
 * were made on, the newer version, and the edits), so rows and paragraphs pair as the engine
 * pairs them, never by address. The preview saves nothing; the save writes the merged file,
 * checked, as the draft's next version, and only once every conflict is decided.
 */
import { readFileSync } from 'node:fs';
import ExcelJS from 'exceljs';
import { afterAll, beforeAll, describe, expect, it } from 'vitest';
import { parseDocx } from '../../src/engine/docx/parse';
import type { RebasePreview } from '../../src/shared/api/drafts';
import type { VersionView } from '../../src/shared/api/records';
import { makeXlsx } from '../helpers';
import {
  ApiClient,
  openTestServices,
  type Reply,
  startTestServer,
  type TestServer,
  type TestServices,
} from './harness';

let s: TestServices;
let server: TestServer;
let ana: ApiClient;
let ws = 0;

beforeAll(async () => {
  s = openTestServices();
  s.db.users.insertAccount({
    id: 'ana',
    name: 'Ana',
    title: '',
    team: '',
    initials: 'A',
    color: '#000',
    email: 'ana@example.com',
    role: 'member',
    passwordHash: await s.identity.passwords.hash('a long password'),
  });
  ws = s.wf.createWorkspace('W', '', { members: { ana: 'owner' } }).id;
  server = await startTestServer(s);
  ana = new ApiClient(server);
  await ana.call('POST', '/auth/sign-in', {
    json: { email: 'ana@example.com', password: 'a long password' },
  });
});

afterAll(async () => {
  await server.close();
  await s.close();
});

const ROWS = [
  ['Item', 'Amount'],
  ['Rent', 100],
  ['Fees', 20],
  ['Tax', 5],
];

/** A workbook draft whose newest version inserted a row above the rows the edits name. */
async function insertedAbove() {
  const file = await s.wf.addFile(
    ws,
    `B${ws}-${Math.random()}.xlsx`,
    await makeXlsx({ S: ROWS }),
    'ana',
  );
  const draft = s.wf.startDraft(file.id, 'd', 'ana');
  const editedOn = s.wf.draft(draft.id).headVersionId;
  // someone saved version N: a row inserted above Fees
  await s.wf.editDraft(
    draft.id,
    [
      { kind: 'insertRow', sheet: 'S', row: 3 },
      { kind: 'set', sheet: 'S', addr: 'A3', input: 'Deposit' },
      { kind: 'set', sheet: 'S', addr: 'B3', input: '50' },
    ],
    'N',
    'ana',
  );
  return { draft, editedOn, onto: s.wf.draft(draft.id).headVersionId };
}

async function cells(versionId: number): Promise<string[][]> {
  const wb = new ExcelJS.Workbook();
  await wb.xlsx.load(
    (await s.blobs.get(s.wf.version(versionId).blob)) as unknown as ExcelJS.Buffer,
  );
  const rows: string[][] = [];
  wb.getWorksheet('S')?.eachRow((row) => {
    rows.push([String(row.getCell(1).value ?? ''), String(row.getCell(2).value ?? '')]);
  });
  return rows;
}

const preview = (draftId: number, body: object): Promise<Reply> =>
  ana.call('POST', `/drafts/${draftId}/rebase-preview`, { json: body });
const rebase = (draftId: number, body: object): Promise<Reply> =>
  ana.call('POST', `/drafts/${draftId}/rebase`, { json: body });

describe('edits put on a newer version of a workbook draft', () => {
  it('land on the row they were made on, however the newer version moved it', async () => {
    const { draft, editedOn, onto } = await insertedAbove();
    // Fees was row 3 when the edit was made: it is row 4 on version N
    const body = { editedOn, onto, edits: [{ kind: 'set', sheet: 'S', addr: 'B3', input: '25' }] };
    const shown = await preview(draft.id, body);
    expect(shown.status, JSON.stringify(shown.json)).toBe(200);
    expect(shown.json).toMatchObject({ editedOn, onto, conflictCount: 0, clean: true });
    expect(s.wf.draft(draft.id).headVersionId).toBe(onto);
    const saved = await rebase(draft.id, { ...body, message: 'Fees' });
    expect(saved.status, JSON.stringify(saved.json)).toBe(200);
    const version = saved.json as VersionView;
    expect(s.wf.draft(draft.id).headVersionId).toBe(version.id);
    expect(await cells(version.id)).toEqual([
      ['Item', 'Amount'],
      ['Rent', '100'],
      ['Deposit', '50'],
      ['Fees', '25'],
      ['Tax', '5'],
    ]);
  });

  it('ask about a cell both changed, naming the sides, and save only once it is decided', async () => {
    const { draft, editedOn } = await insertedAbove();
    // version N+1 changes Fees too
    await s.wf.editDraft(
      draft.id,
      [{ kind: 'set', sheet: 'S', addr: 'B4', input: '30' }],
      'N+1',
      'ana',
    );
    const onto = s.wf.draft(draft.id).headVersionId;
    const n = s.wf.version(onto).number;
    const body = { editedOn, onto, edits: [{ kind: 'set', sheet: 'S', addr: 'B3', input: '25' }] };
    const shown = (await preview(draft.id, body)).json as RebasePreview;
    expect(shown).toMatchObject({ conflictCount: 1, unresolved: 1, decided: 0, clean: false });
    const [conflict] = shown.conflicts;
    const labels = Object.fromEntries(conflict.options.map((o) => [o.key, o.label]));
    expect(labels).toMatchObject({ main: `Use version ${n}’s`, branch: 'Keep yours' });
    // undecided: nothing saved
    const refused = await rebase(draft.id, body);
    expect(refused.status).toBe(409);
    expect(refused.json).toMatchObject({ reason: 'unresolved_conflicts', conflictCount: 1 });
    expect(s.wf.draft(draft.id).headVersionId).toBe(onto);
    // a decision it does not offer is refused, naming it; one it does not have is gone
    const wrong = await preview(draft.id, { ...body, resolutions: { [conflict.id]: 'nope' } });
    expect(wrong.status).toBe(400);
    const decided = { ...body, resolutions: { [conflict.id]: 'branch', 'cell|S|99|99': 'main' } };
    expect((await preview(draft.id, decided)).json).toMatchObject({
      clean: true,
      decided: 1,
      gone: ['cell|S|99|99'],
      goneCount: 1,
    });
    const saved = await rebase(draft.id, decided);
    expect(saved.status, JSON.stringify(saved.json)).toBe(200);
    expect((await cells((saved.json as VersionView).id))[3]).toEqual(['Fees', '25']);
  });

  it('refuse a version that is no longer the newest, or that is not of the draft', async () => {
    const { draft, editedOn, onto } = await insertedAbove();
    await s.wf.editDraft(
      draft.id,
      [{ kind: 'set', sheet: 'S', addr: 'A1', input: 'What' }],
      'N+1',
      'ana',
    );
    const body = { editedOn, onto, edits: [{ kind: 'set', sheet: 'S', addr: 'B3', input: '25' }] };
    for (const reply of [await preview(draft.id, body), await rebase(draft.id, body)])
      expect(reply.json).toMatchObject({ reason: 'head_moved' });
    const other = await insertedAbove();
    const elsewhere = {
      ...body,
      editedOn: other.editedOn,
      onto: s.wf.draft(draft.id).headVersionId,
    };
    expect((await preview(draft.id, elsewhere)).status).toBe(404);
    // edits of the other kind
    const blocks = {
      editedOn,
      onto: s.wf.draft(draft.id).headVersionId,
      blocks: [{ index: 0, text: 'x' }],
    };
    expect((await preview(draft.id, blocks)).status).toBe(400);
  });
});

describe('edits put on a newer version of a document draft', () => {
  it('land on the paragraph they were made on, however the newer version moved it', async () => {
    const bytes = readFileSync('examples/Office Lease - as sent to tenant.docx');
    const file = await s.wf.addFile(ws, 'Lease.docx', bytes, 'ana');
    const draft = s.wf.startDraft(file.id, 'd', 'ana');
    const editedOn = s.wf.draft(draft.id).headVersionId;
    const before = (await parseDocx(bytes)).blocks;
    const target = before.findIndex((b, i) => i > 2 && b.kind === 'p' && b.text.trim().length > 20);
    // version N inserts a paragraph at the top
    await s.wf.editDocDraft(
      draft.id,
      [{ index: 0, text: 'A new opening paragraph.', op: 'insertAfter' }],
      'N',
      'ana',
    );
    const onto = s.wf.draft(draft.id).headVersionId;
    const body = { editedOn, onto, blocks: [{ index: target, text: 'Our own wording here.' }] };
    expect((await preview(draft.id, body)).json).toMatchObject({ conflictCount: 0, clean: true });
    const saved = await rebase(draft.id, body);
    expect(saved.status, JSON.stringify(saved.json)).toBe(200);
    const after = (
      await parseDocx(await s.blobs.get(s.wf.version((saved.json as VersionView).id).blob))
    ).blocks;
    expect(after[1].text).toBe('A new opening paragraph.');
    expect(after[target + 1].text).toBe('Our own wording here.');
    expect(after[target].text).toBe(before[target - 1].text);
  });
});
