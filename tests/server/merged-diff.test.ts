/**
 * The merged file as a diff before merging: what Main would become with these decisions, as
 * Main → merged or draft → merged, a sheet at a time, with the places each decision wrote. It
 * writes nothing, needs the right to merge, and is bounded and limited like the preview.
 */
import { readFileSync } from 'node:fs';
import { afterAll, beforeAll, describe, expect, it } from 'vitest';
import { parseDocx } from '../../src/engine/docx/parse';
import { decisionsToken, MERGED_DIFFS_PER_PERSON } from '../../src/shared/api/change-requests';
import { DECISIONS_TRACED } from '../../src/server/work/tasks/merging';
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
let vic: ApiClient;
/** asks only in the test of the limit */
let una: ApiClient;
let ws = 0;

const PASSWORD = 'a long password';

async function account(id: string): Promise<ApiClient> {
  s.db.users.insertAccount({
    id,
    name: id,
    title: '',
    team: '',
    initials: id[0].toUpperCase(),
    color: '#000',
    email: `${id}@example.com`,
    role: 'member',
    passwordHash: await s.identity.passwords.hash(PASSWORD),
  });
  const client = new ApiClient(server);
  await client.call('POST', '/auth/sign-in', {
    json: { email: `${id}@example.com`, password: PASSWORD },
  });
  return client;
}

beforeAll(async () => {
  s = openTestServices();
  server = await startTestServer(s);
  ana = await account('ana');
  vic = await account('vic');
  una = await account('una');
  ws = s.wf.createWorkspace('W', '', { members: { ana: 'owner', vic: 'viewer', una: 'owner' } }).id;
}, PATIENT_TEST_MS);

afterAll(async () => {
  await server.close();
  await s.close();
}, PATIENT_TEST_MS);

interface Cell {
  input?: string;
  value?: unknown;
}
interface Sheet {
  name: string;
  cells: Record<string, Cell>;
}
interface Change {
  newAddr: string;
  oldAddr: string;
}
interface Place {
  conflictId: string;
  sheet?: string;
  cells?: string[];
  block?: number;
}
interface Answer {
  kind: string;
  sheets: Array<{ name: string; status: string; changes: number }>;
  sheet: string | null;
  before: { sheets: Sheet[]; blocks?: Array<{ text: string }> };
  after: { sheets: Sheet[]; blocks?: Array<{ text: string }> };
  diff: { sheets: Array<{ changes: Change[] }>; blocks?: Array<{ status: string }> };
  decided: Place[];
  undecided: Place[];
  unplaced: string[];
  unplacedCount: number;
  unresolved: number;
  decisions: string;
  outputs: unknown;
  mainVersionId: number;
  draftVersionId: number;
}

/** A cell's value as the model holds it, by A1 address on a small sheet. */
function at(sheet: Sheet, addr: string): unknown {
  const c = addr.charCodeAt(0) - 64;
  const r = Number(addr.slice(1));
  return sheet.cells[`${r}:${c}`]?.value;
}

const changed = (a: Answer): string[] => a.diff.sheets[0].changes.map((c) => c.newAddr).toSorted();

/**
 * Main moved since the draft started: Rent and Fees changed on Main; the draft changed Rent
 * another way (a conflict), Tax, and a cell on its second sheet.
 */
async function workbookRequest() {
  const book = await makeXlsx({
    S: [
      ['Item', 'Amount'],
      ['Rent', 100],
      ['Fees', 20],
      ['Tax', 5],
    ],
    T: [['Note', 'x']],
  });
  const file = await s.wf.addFile(ws, `M${Math.random()}.xlsx`, book, 'ana');
  const mine = s.wf.startDraft(file.id, 'mine', 'ana');
  const theirs = s.wf.startDraft(file.id, 'theirs', 'una');
  await s.wf.editDraft(
    theirs.id,
    [
      { kind: 'set', sheet: 'S', addr: 'B2', input: '110' },
      { kind: 'set', sheet: 'S', addr: 'B3', input: '25' },
    ],
    'Main',
    'una',
  );
  await mergedByUna(theirs.id);
  await s.wf.editDraft(
    mine.id,
    [
      { kind: 'set', sheet: 'S', addr: 'B2', input: '120' },
      { kind: 'set', sheet: 'S', addr: 'B4', input: '7' },
      { kind: 'set', sheet: 'T', addr: 'B1', input: 'y' },
    ],
    'Mine',
    'ana',
  );
  const cr = await s.wf.openChangeRequest(mine.id, 'Mine', '', [], 'ana');
  const plan = await s.wf.computeMerge(cr.id);
  return { cr, conflict: plan.conflicts[0].id, plan };
}

/** Una's draft, approved by Ana and merged: Main moves */
async function mergedByUna(draftId: number): Promise<void> {
  const first = await s.wf.openChangeRequest(draftId, 'Main', '', ['ana'], 'una');
  s.wf.review(first.id, 'approved', '', 'ana', s.wf.draft(draftId).headVersionId);
  await s.wf.merge(first.id, {}, 'ana');
}

const ask = (who: ApiClient, crId: number, body: object): Promise<Reply> =>
  who.call('POST', `/change-requests/${crId}/merged-diff`, { json: body });

async function answer(crId: number, body: object): Promise<Answer> {
  const reply = await ask(ana, crId, body);
  expect(reply.status, JSON.stringify(reply.json)).toBe(200);
  return reply.json as Answer;
}

describe('the merged workbook as a diff before merging', () => {
  it('shows Main → merged a sheet at a time, undecided conflicts as Main for now', async () => {
    const { cr, plan, conflict } = await workbookRequest();
    const shown = await answer(cr.id, {});
    expect(shown).toMatchObject({
      kind: 'xlsx',
      sheet: 'S',
      unresolved: 1,
      decided: [],
      decisions: decisionsToken({}),
      mainVersionId: plan.main.id,
      draftVersionId: plan.head.id,
    });
    expect(shown.sheets.map((x) => [x.name, x.changes > 0])).toEqual([
      ['S', true],
      ['T', true],
    ]);
    // one sheet each, in the workbook's own shape
    expect(shown.before.sheets.map((x) => x.name)).toEqual(['S']);
    expect(shown.after.sheets.map((x) => x.name)).toEqual(['S']);
    expect(shown.diff.sheets).toHaveLength(1);
    // Main's Rent stays for now; the draft's Tax comes in
    expect(at(shown.after.sheets[0], 'B2')).toBe(110);
    expect(at(shown.after.sheets[0], 'B4')).toBe(7);
    expect(changed(shown)).toEqual(['B4']);
    // the conflict is marked as not decided yet, where it sits
    expect(shown.undecided).toEqual([{ conflictId: conflict, sheet: 'S', cells: ['B2'] }]);
    expect(shown).toMatchObject({ unplaced: [], unplacedCount: 0 });
  });

  it('shows each decision where it wrote, and only that sheet when asked for another', async () => {
    const { cr, conflict } = await workbookRequest();
    const resolutions = { [conflict]: 'branch' };
    const shown = await answer(cr.id, { resolutions });
    expect(shown).toMatchObject({ unresolved: 0, decisions: decisionsToken(resolutions) });
    expect(at(shown.after.sheets[0], 'B2')).toBe(120);
    expect(changed(shown)).toEqual(['B2', 'B4']);
    expect(shown.decided).toEqual([{ conflictId: conflict, sheet: 'S', cells: ['B2'] }]);
    expect(shown.undecided).toEqual([]);
    // a decision on another sheet is not this sheet's
    const other = await answer(cr.id, { resolutions, sheet: 'T' });
    expect(other.sheet).toBe('T');
    expect(other.after.sheets.map((x) => x.name)).toEqual(['T']);
    expect(other.decided).toEqual([]);
    expect(changed(other)).toEqual(['B1']);
  });

  it('shows draft → merged: what Main brings to the draft', async () => {
    const { cr, conflict } = await workbookRequest();
    const shown = await answer(cr.id, { resolutions: { [conflict]: 'main' }, against: 'draft' });
    expect(at(shown.before.sheets[0], 'B2')).toBe(120);
    expect(at(shown.after.sheets[0], 'B2')).toBe(110);
    expect(changed(shown)).toEqual(['B2', 'B3']);
    // a decision to keep Main's is still a decision, and says where it wrote
    expect(shown.decided).toEqual([{ conflictId: conflict, sheet: 'S', cells: ['B2'] }]);
  });

  it('writes nothing, needs the right to merge, and refuses a sheet it does not have', async () => {
    const { cr, conflict } = await workbookRequest();
    const versions = s.db.versions.countInDraft(cr.draftId);
    const main = s.wf.file(cr.fileId).mainVersionId;
    await answer(cr.id, { resolutions: { [conflict]: 'branch' } });
    expect(s.db.versions.countInDraft(cr.draftId)).toBe(versions);
    expect(s.wf.file(cr.fileId).mainVersionId).toBe(main);
    expect(s.wf.cr(cr.id).status).toBe('open');
    expect((await ask(vic, cr.id, {})).status).toBe(403);
    expect((await ask(ana, cr.id, { sheet: 'Nowhere' })).status).toBe(404);
    expect((await ask(ana, cr.id, { resolutions: { [conflict]: 'nonsense' } })).status).toBe(400);
  });

  it('refuses more decisions than any merge has, counted before the body is read', async () => {
    const { cr } = await workbookRequest();
    const resolutions = Object.fromEntries(
      Array.from({ length: 100_001 }, (_, i) => [`c${i}`, 'main']),
    );
    const reply = await ask(ana, cr.id, { resolutions });
    expect(reply.status).toBe(400);
    expect((reply.json as { fields: unknown[] }).fields).toHaveLength(1);
  });

  it(`is limited to ${MERGED_DIFFS_PER_PERSON.max} a minute for each person`, async () => {
    const { cr } = await workbookRequest();
    let status = 0;
    for (let i = 0; i <= MERGED_DIFFS_PER_PERSON.max; i++)
      status = (await ask(una, cr.id, {})).status;
    expect(status).toBe(429);
  });
});

/**
 * A document request where Main and the draft each rewrote the same `count` paragraphs, each
 * a conflict, and the draft rewrote one more of its own.
 */
async function documentRequest(count: number) {
  const bytes = readFileSync('examples/Office Lease - as sent to tenant.docx');
  const file = await s.wf.addFile(ws, `L${Math.random()}.docx`, bytes, 'ana');
  // first, enough clauses on Main to rewrite
  const setup = s.wf.startDraft(file.id, 'clauses', 'una');
  await s.wf.editDocDraft(
    setup.id,
    Array.from({ length: 2 * count + 2 }, (_, n) => ({
      index: 0,
      text: `Clause ${n}, which says something of its own.`,
      op: 'insertAfter' as const,
    })),
    'Clauses',
    'una',
  );
  await mergedByUna(setup.id);
  const main = s.wf.version(s.wf.file(file.id).mainVersionId);
  const blocks = (await parseDocx(await s.blobs.get(main.blob))).blocks;
  const clauses = blocks.flatMap((b, i) => (b.text.startsWith('Clause ') ? [i] : []));
  // every other one, so no two rewritten paragraphs touch
  const spaced = clauses.filter((_, i) => i % 2 === 0);
  expect(spaced.length).toBeGreaterThan(count);
  const targets = spaced.slice(0, count);
  const own = spaced[count];
  const mine = s.wf.startDraft(file.id, 'mine', 'ana');
  const theirs = s.wf.startDraft(file.id, 'theirs', 'una');
  await s.wf.editDocDraft(
    theirs.id,
    targets.map((index, n) => ({ index, text: `Main’s wording ${n}.` })),
    'M',
    'una',
  );
  await mergedByUna(theirs.id);
  await s.wf.editDocDraft(
    mine.id,
    [
      ...targets.map((index, n) => ({ index, text: `The draft’s wording ${n}.` })),
      { index: own, text: 'Another of the draft’s.' },
    ],
    'D',
    'ana',
  );
  const cr = await s.wf.openChangeRequest(mine.id, 'Mine', '', [], 'ana');
  const conflicts = (await s.wf.computeMerge(cr.id)).conflicts.map((c) => c.id);
  expect(conflicts).toHaveLength(count);
  return { cr, conflicts };
}

const textAt = (a: Answer, place: Place): string | undefined =>
  a.after.blocks?.[place.block ?? -1]?.text;

describe('the merged document as a diff before merging', () => {
  it('marks a paragraph not decided yet where it sits, showing Main’s', async () => {
    const { cr, conflicts } = await documentRequest(1);
    const shown = await answer(cr.id, {});
    expect(shown.decided).toEqual([]);
    expect(shown.undecided.map((p) => p.conflictId)).toEqual(conflicts);
    expect(textAt(shown, shown.undecided[0])).toBe('Main’s wording 0.');
    expect(shown).toMatchObject({ unplaced: [], unplacedCount: 0 });
  });

  it('places every paragraph conflict, however many, from the merge itself', async () => {
    // more than a workbook's conflicts other than a cell's are looked for, one merge each
    const { cr, conflicts } = await documentRequest(3 * DECISIONS_TRACED);
    // all decided but the last; the first keeps Main's
    const resolutions = Object.fromEntries(
      conflicts.slice(0, -1).map((id, i) => [id, i === 0 ? 'main' : 'branch']),
    );
    const shown = await answer(cr.id, { resolutions });
    expect(shown).toMatchObject({ unplaced: [], unplacedCount: 0 });
    const decided = new Map(shown.decided.map((p) => [p.conflictId, p]));
    expect([...decided.keys()].toSorted()).toEqual(conflicts.slice(0, -1).toSorted());
    // a decision keeping Main's is where Main's paragraph stays; the others where they wrote
    expect(textAt(shown, decided.get(conflicts[0]) as Place)).toBe('Main’s wording 0.');
    for (const id of conflicts.slice(1, -1))
      expect(textAt(shown, decided.get(id) as Place)).toMatch(/^The draft’s wording/);
    // the one not decided sits where Main's stands in for it
    expect(shown.undecided.map((p) => p.conflictId)).toEqual([conflicts.at(-1)]);
    expect(textAt(shown, shown.undecided[0])).toBe(`Main’s wording ${conflicts.length - 1}.`);
  });

  it('comes whole, with the paragraph each decision wrote', async () => {
    const bytes = readFileSync('examples/Office Lease - as sent to tenant.docx');
    const blocks = (await parseDocx(bytes)).blocks;
    const target = blocks.findIndex((b, i) => i > 2 && b.kind === 'p' && b.text.trim().length > 20);
    const other = blocks.findIndex(
      (b, i) => i > target + 2 && b.kind === 'p' && b.text.trim().length > 20,
    );
    const file = await s.wf.addFile(ws, `L${Math.random()}.docx`, bytes, 'ana');
    const mine = s.wf.startDraft(file.id, 'mine', 'ana');
    const theirs = s.wf.startDraft(file.id, 'theirs', 'una');
    await s.wf.editDocDraft(theirs.id, [{ index: target, text: 'Main’s wording.' }], 'M', 'una');
    await mergedByUna(theirs.id);
    await s.wf.editDocDraft(
      mine.id,
      [
        { index: target, text: 'The draft’s wording.' },
        { index: other, text: 'Another of the draft’s.' },
      ],
      'D',
      'ana',
    );
    const cr = await s.wf.openChangeRequest(mine.id, 'Mine', '', [], 'ana');
    const conflict = (await s.wf.computeMerge(cr.id)).conflicts[0].id;
    const shown = await answer(cr.id, { resolutions: { [conflict]: 'branch' } });
    expect(shown).toMatchObject({ kind: 'docx', sheets: [], sheet: null, outputs: null });
    expect(shown.decided).toHaveLength(1);
    const { block } = shown.decided[0];
    expect(shown.decided[0].conflictId).toBe(conflict);
    expect(shown.after.blocks?.[block ?? -1]?.text).toBe('The draft’s wording.');
    expect(shown.after.blocks?.map((b) => b.text)).toContain('Another of the draft’s.');
  });
});

describe('a document request whose paragraph conflicts are decided', () => {
  it('merges through the server as decided, each side where it was chosen', async () => {
    const { cr, conflicts } = await documentRequest(2);
    const resolutions = { [conflicts[0]]: 'branch', [conflicts[1]]: 'main' };
    // as the merge page shows it first
    const shown = await answer(cr.id, { resolutions });
    // the decision keeping Main's is marked where Main's paragraph stays
    expect(shown).toMatchObject({ unresolved: 0, unplaced: [], unplacedCount: 0 });
    expect(shown.decided.map((p) => p.conflictId).toSorted()).toEqual([...conflicts].toSorted());
    s.wf.review(cr.id, 'approved', '', 'una', s.wf.draft(cr.draftId).headVersionId);
    const preview = await ana.call('POST', `/change-requests/${cr.id}/merge-preview`, {
      json: { resolutions },
    });
    expect(preview.status, JSON.stringify(preview.json).slice(0, 300)).toBe(200);
    const { mainVersionId, draftVersionId } = preview.json as {
      mainVersionId: number;
      draftVersionId: number;
    };
    const merged = await ana.call('POST', `/change-requests/${cr.id}/merge`, {
      json: { resolutions, mainVersionId, draftVersionId },
    });
    expect(merged.status, JSON.stringify(merged.json).slice(0, 500)).toBe(200);
    const main = s.wf.version(s.wf.file(cr.fileId).mainVersionId);
    const texts = (await parseDocx(await s.blobs.get(main.blob))).blocks.map((b) => b.text);
    expect(texts).toContain('The draft’s wording 0.');
    expect(texts).toContain('Main’s wording 1.');
    expect(texts).toContain('Another of the draft’s.');
    expect(texts).not.toContain('Main’s wording 0.');
    expect(texts).not.toContain('The draft’s wording 1.');
  });
});
