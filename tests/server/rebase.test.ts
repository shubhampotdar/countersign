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
import {
  EDITS_PER_PERSON,
  REBASE_PREVIEWS_PER_PERSON,
  type RebasePreview,
} from '../../src/shared/api/drafts';
import type { VersionView } from '../../src/shared/api/records';
import { makeXlsx } from '../helpers';
import {
  ApiClient,
  openTestServices,
  type Reply,
  startTestServer,
  type TestServer,
  type TestServices,
  PATIENT_TEST_MS,
} from './harness';

let s: TestServices;
let server: TestServer;
let ana: ApiClient;
/** asks only in the tests of the limits */
let eve: ApiClient;
let ws = 0;

beforeAll(async () => {
  s = openTestServices();
  for (const id of ['ana', 'eve'])
    s.db.users.insertAccount({
      id,
      name: id,
      title: '',
      team: '',
      initials: id[0].toUpperCase(),
      color: '#000',
      email: `${id}@example.com`,
      role: 'member',
      passwordHash: await s.identity.passwords.hash('a long password'),
    });
  ws = s.wf.createWorkspace('W', '', { members: { ana: 'owner', eve: 'owner' } }).id;
  server = await startTestServer(s);
  ana = new ApiClient(server);
  eve = new ApiClient(server);
  for (const [who, client] of [
    ['ana', ana],
    ['eve', eve],
  ] as const)
    await client.call('POST', '/auth/sign-in', {
      json: { email: `${who}@example.com`, password: 'a long password' },
    });
}, PATIENT_TEST_MS);

/** How many files are stored. */
async function storedFiles(): Promise<number> {
  let n = 0;
  for await (const _ of s.blobs.list()) n++;
  return n;
}

afterAll(async () => {
  await server.close();
  await s.close();
}, PATIENT_TEST_MS);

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
    expect(labels).toMatchObject({ main: `Use draft version ${n}’s`, branch: 'Keep yours' });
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

describe('what putting edits on a newer version costs', () => {
  it('stores no file for a preview, however many are asked for', async () => {
    const { draft, editedOn, onto } = await insertedAbove();
    const before = await storedFiles();
    for (let i = 0; i < 100; i++)
      await s.wf.previewRebase(draft.id, {
        editedOn,
        onto,
        edits: [{ kind: 'set', sheet: 'S', addr: 'B3', input: String(i) }],
        blocks: [],
        resolutions: {},
      });
    expect((await storedFiles()) - before).toBeLessThanOrEqual(1);
  });

  it('stores no file for a save it refuses, undecided or decided wrongly', async () => {
    const { draft, editedOn } = await insertedAbove();
    await s.wf.editDraft(
      draft.id,
      [{ kind: 'set', sheet: 'S', addr: 'B4', input: '30' }],
      'N+1',
      'ana',
    );
    const onto = s.wf.draft(draft.id).headVersionId;
    const body = (i: number) => ({
      editedOn,
      onto,
      edits: [
        { kind: 'set', sheet: 'S', addr: 'B3', input: '25' },
        { kind: 'set', sheet: 'S', addr: 'D9', input: `v${i}` },
      ],
    });
    const [conflict] = ((await preview(draft.id, body(0))).json as RebasePreview).conflicts;
    const before = await storedFiles();
    for (let i = 0; i < 5; i++) {
      const undecided = await rebase(draft.id, body(i));
      expect(undecided.json).toMatchObject({ reason: 'unresolved_conflicts', conflictCount: 1 });
      const wrong = await rebase(draft.id, { ...body(i), resolutions: { [conflict.id]: 'nope' } });
      expect(wrong.status).toBe(400);
    }
    expect(await storedFiles()).toBe(before);
    expect(s.wf.draft(draft.id).headVersionId).toBe(onto);
    // decided, it saves: the edited file and the merged one
    const saved = await rebase(draft.id, { ...body(9), resolutions: { [conflict.id]: 'branch' } });
    expect(saved.status, JSON.stringify(saved.json)).toBe(200);
    expect((await storedFiles()) - before).toBe(2);
  });

  it('counts each save as a version saved, and limits previews each person asks for', async () => {
    const { draft, editedOn } = await insertedAbove();
    const edits = [{ kind: 'set', sheet: 'S', addr: 'B3', input: '1' }];
    let saved = 0;
    let status = 200;
    while (status === 200 && saved < 2 * EDITS_PER_PERSON.max) {
      const onto = s.wf.draft(draft.id).headVersionId;
      const reply = await eve.call('POST', `/drafts/${draft.id}/rebase`, {
        json: { editedOn: onto, onto, edits: [{ ...edits[0], input: String(saved + 2) }] },
      });
      status = reply.status;
      if (status === 409) throw new Error(JSON.stringify(reply.json));
      if (status === 200) saved++;
    }
    expect(status).toBe(429);
    expect(saved).toBe(EDITS_PER_PERSON.max);
    // saving through /edits is refused too: one limit for both
    const head = s.wf.draft(draft.id).headVersionId;
    const edited = await eve.call('POST', `/drafts/${draft.id}/edits`, {
      json: { edits: [{ ...edits[0], input: '999' }], headVersionId: head },
    });
    expect(edited.status).toBe(429);
    let previews = 0;
    status = 200;
    while (status === 200 && previews < 500) {
      const onto = s.wf.draft(draft.id).headVersionId;
      status = (
        await eve.call('POST', `/drafts/${draft.id}/rebase-preview`, {
          json: { editedOn, onto, edits },
        })
      ).status;
      if (status === 200) previews++;
    }
    expect(status).toBe(429);
    expect(previews).toBe(REBASE_PREVIEWS_PER_PERSON.max);
  });
});

describe('a plain save through a rebase', () => {
  it('keeps the cells it could not recalculate marked, as a save of the same edit does', async () => {
    const book = await makeXlsx({ S: [[5, '=INDIRECT("A1")*2']] });
    const file = await s.wf.addFile(ws, `R${Math.random()}.xlsx`, book, 'ana');
    const edits = [{ kind: 'set', sheet: 'S', addr: 'A1', input: '7' }];
    const one = s.wf.startDraft(file.id, 'edits', 'ana');
    const two = s.wf.startDraft(file.id, 'rebase', 'ana');
    const head = (d: { id: number }) => s.wf.draft(d.id).headVersionId;
    const edited = await ana.call('POST', `/drafts/${one.id}/edits`, {
      json: { edits, headVersionId: head(one) },
    });
    const rebased = await rebase(two.id, { editedOn: head(two), onto: head(two), edits });
    expect(rebased.status, JSON.stringify(rebased.json)).toBe(200);
    const marks = (reply: Reply) => s.wf.version((reply.json as VersionView).id).notRecalculated;
    expect(edited.status, JSON.stringify(edited.json)).toBe(200);
    expect(marks(edited)).toBe(JSON.stringify(['S!B1']));
    expect(marks(rebased)).toBe(marks(edited));
  });
});

describe('one conflict of a rebase, whole', () => {
  it('is read with the rebase it is of, where the preview clips it, after the access check', async () => {
    const { draft, editedOn } = await insertedAbove();
    const long = 'A long note. '.repeat(400);
    await s.wf.editDraft(
      draft.id,
      [{ kind: 'set', sheet: 'S', addr: 'A4', input: long }],
      'N+1',
      'ana',
    );
    const onto = s.wf.draft(draft.id).headVersionId;
    const n = s.wf.version(onto).number;
    const body = {
      editedOn,
      onto,
      edits: [{ kind: 'set', sheet: 'S', addr: 'A3', input: 'Ours' }],
    };
    const shown = (await preview(draft.id, body)).json as RebasePreview;
    const [clipped] = shown.conflicts;
    expect(JSON.stringify(clipped)).not.toContain(long);
    const read = (json: object, who = ana) =>
      who.call('POST', `/drafts/${draft.id}/rebase-conflict`, { json });
    const whole = await read({ ...body, conflictId: clipped.id });
    expect(whole.status, JSON.stringify(whole.json).slice(0, 300)).toBe(200);
    const { conflict } = whole.json as {
      conflict: { main?: { text: string }; options: Array<{ key: string; label: string }> };
    };
    expect(JSON.stringify(conflict)).toContain(long.trim());
    expect(Object.fromEntries(conflict.options.map((o) => [o.key, o.label]))).toMatchObject({
      main: `Use draft version ${n}’s`,
      branch: 'Keep yours',
    });
    expect(whole.json).toMatchObject({ editedOn, onto });
    expect((await read({ ...body, conflictId: 'cell|S|99|99' })).status).toBe(404);
    // someone outside the workspace is told only that
    s.db.users.insertAccount({
      id: 'out',
      name: 'out',
      title: '',
      team: '',
      initials: 'O',
      color: '#000',
      email: 'out@example.com',
      role: 'member',
      passwordHash: await s.identity.passwords.hash('a long password'),
    });
    const out = new ApiClient(server);
    await out.call('POST', '/auth/sign-in', {
      json: { email: 'out@example.com', password: 'a long password' },
    });
    expect((await read({ ...body, conflictId: clipped.id }, out)).status).toBe(404);
  });
});

describe('edits put on a newer version of a long document', () => {
  it('pair every paragraph as the merge pairs them, and save each conflict as decided', async () => {
    const bytes = readFileSync('examples/Office Lease - as sent to tenant.docx');
    const file = await s.wf.addFile(ws, `Long${Math.random()}.docx`, bytes, 'ana');
    const draft = s.wf.startDraft(file.id, 'd', 'ana');
    const CLAUSES = 2000;
    await s.wf.editDocDraft(
      draft.id,
      Array.from({ length: CLAUSES }, (_, n) => ({
        index: 0,
        text: `Clause ${CLAUSES - n}: the tenant shall keep this part of the premises in good order.`,
        op: 'insertAfter' as const,
      })),
      'Long',
      'ana',
    );
    const editedOn = s.wf.draft(draft.id).headVersionId;
    const blocks = (await parseDocx(await s.blobs.get(s.wf.version(editedOn).blob))).blocks;
    const at = (n: number) => blocks.findIndex((b) => b.text.startsWith(`Clause ${n}:`));
    // version N: a new paragraph between clauses 2 and 3, which nobody rewrote, and every tenth
    // clause rewritten
    await s.wf.editDocDraft(
      draft.id,
      [
        ...Array.from({ length: CLAUSES / 10 }, (_, k) => ({
          index: at(10 * k + 1),
          text: `Clause ${10 * k + 1}: version N's wording.`,
        })),
        { index: at(2), text: 'A new paragraph.', op: 'insertAfter' as const },
        // and one right after a clause both rewrite: carried on its own, whichever wording wins
        { index: at(11), text: 'Parking is free on weekends.', op: 'insertAfter' as const },
        // and one right before a clause both rewrite: kept before it
        { index: at(20), text: 'Deposits are held in trust.', op: 'insertAfter' as const },
      ],
      'N',
      'ana',
    );
    const onto = s.wf.draft(draft.id).headVersionId;
    // yours: every fifth clause, so half of N's rewrites are rewritten by both
    const both = Array.from({ length: CLAUSES / 5 }, (_, k) => ({
      index: at(5 * k + 1),
      text: `Clause ${5 * k + 1}: our wording.`,
    }));
    const started = Date.now();
    const shown = await preview(draft.id, { editedOn, onto, blocks: both });
    expect(shown.status, JSON.stringify(shown.json).slice(0, 300)).toBe(200);
    const page = shown.json as RebasePreview;
    expect(page.conflictCount).toBe(CLAUSES / 10);
    expect(page.conflicts).toHaveLength(Math.min(50, CLAUSES / 10));
    // every conflict, a page at a time, each once
    const ids: string[] = [];
    for (let from = 0; from < page.conflictCount; from += page.conflicts.length) {
      const next = await preview(draft.id, { editedOn, onto, blocks: both, conflictsFrom: from });
      ids.push(...(next.json as RebasePreview).conflicts.map((c) => c.id));
    }
    expect(new Set(ids).size).toBe(CLAUSES / 10);
    // every conflict decided for ours, and the clauses only we rewrote, put on version N
    const saved = await rebase(draft.id, {
      editedOn,
      onto,
      blocks: both,
      resolutions: Object.fromEntries(ids.map((id) => [id, 'branch'])),
    });
    expect(saved.status, JSON.stringify(saved.json).slice(0, 300)).toBe(200);
    expect(Date.now() - started).toBeLessThan(60_000);
    const after = (
      await parseDocx(await s.blobs.get(s.wf.version((saved.json as VersionView).id).blob))
    ).blocks.map((b) => b.text);
    // everything moved by version N's new paragraph, which stays where N put it
    expect(after.indexOf('A new paragraph.')).toBe(
      after.findIndex((t) => t.startsWith('Clause 3:')) - 1,
    );
    // ours where both rewrote, decided so; ours where only we did
    expect(after).toContain('Clause 11: our wording.');
    expect(after.indexOf('Deposits are held in trust.')).toBe(
      after.indexOf('Clause 21: our wording.') - 1,
    );
    expect(after.indexOf('Parking is free on weekends.')).toBe(
      after.indexOf('Clause 11: our wording.') + 1,
    );
    expect(after).toContain(`Clause ${CLAUSES - 9}: our wording.`);
    expect(after).toContain('Clause 6: our wording.');
    expect(after.some((t) => t.includes("version N's wording"))).toBe(false);
    expect(after.filter((t) => t.startsWith('Clause ')).length).toBe(CLAUSES);
  }, 120_000);
});

describe('edits made on a version locked as a release', () => {
  it('are put on the newest, leaving the locked version as it was', async () => {
    const { draft, editedOn, onto } = await insertedAbove();
    // the draft's starting point is Main's version, locked and named
    const start = s.wf.draft(draft.id).baseVersionId;
    s.wf.lockVersion(start, 'Signed', 'ana');
    const before = s.wf.version(start);
    const body = {
      editedOn: start,
      onto,
      edits: [{ kind: 'set', sheet: 'S', addr: 'B3', input: '25' }],
    };
    expect(editedOn).toBe(start);
    expect((await preview(draft.id, body)).status).toBe(200);
    const saved = await rebase(draft.id, body);
    expect(saved.status, JSON.stringify(saved.json)).toBe(200);
    expect(s.wf.version(start)).toEqual(before);
    expect(s.wf.file(s.wf.draft(draft.id).fileId).mainVersionId).toBe(start);
    expect((await cells((saved.json as VersionView).id))[3]).toEqual(['Fees', '25']);
  });
});
