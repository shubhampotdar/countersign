/**
 * "Nothing is lost in writing" (xlsx.nothing-lost) also runs at merge time:
 * base is Main's version, head is the merged file read back from the bytes
 * the writer made. The merge preview shows it, a failure blocks where checks
 * are required, and what the writer lost or could not recalculate is kept in
 * the merge record and the evidence pack. So is what the merge did not carry
 * (`notCarried`, from the self-check): formatting and parts beyond the cells.
 */
import { afterEach, expect, it } from 'vitest';
import { mergeRecordOf } from '../../src/server/api/change-requests';
import { Refusal } from '../../src/server/errors';
import { NOT_CARRIED_ENTRY_CHARS, NOT_CARRIED_SHOWN } from '../../src/shared/api/change-requests';
import { buildEvidence } from '../../src/server/evidence';
import type { EngineWork } from '../../src/server/work/engine-work';
import { Workflow } from '../../src/server/workflow';
import { makeXlsx } from '../helpers';
import {
  addPeople,
  ApiClient,
  openTestServices,
  startTestServer,
  type TestServices,
} from './harness';

let s: TestServices;
afterEach(() => s.close());

type Patch = (
  name: string,
  value: Record<string, unknown>,
  args: unknown,
) => Record<string, unknown> | Promise<Record<string, unknown>>;

/** The engine, with some task results changed. */
function patched(engine: EngineWork, patch: Patch): EngineWork {
  return {
    ready: () => engine.ready(),
    close: () => engine.close(),
    destroy: () => engine.destroy(),
    run: (async (name: string, args: unknown) =>
      patch(
        name,
        (await engine.run(name as never, args as never)) as Record<string, unknown>,
        args,
      )) as EngineWork['run'],
  };
}

/**
 * Two approved changes to different cells (three with `third`); the first
 * merged, so the second is written by merging.
 */
async function secondOfTwo(patch: Patch = (_n, v) => v, requireChecks = true, third = false) {
  s = openTestServices();
  const wf = new Workflow(s.db, s.blobs, s.log, patched(s.engine, patch));
  addPeople(s, [
    ['ana', 'Ana', 'Analyst'],
    ['vp', 'Vera', 'VP'],
  ]);
  const ws = wf.createWorkspace('T', '', {
    members: { ana: 'owner', vp: 'owner' },
    requireChecks,
  });
  const book = await makeXlsx({
    S: [
      ['Rent', 100],
      ['Vacancy', 0.05],
    ],
  });
  const file = await wf.addFile(ws.id, 'Model.xlsx', book, 'ana');
  const crs = [];
  const cells = [['B1', '110'], ['B2', '0.07'], ...(third ? [['A1', 'Rents']] : [])];
  for (const [addr, input] of cells) {
    const draft = wf.startDraft(file.id, addr, 'ana');
    await wf.editDraft(draft.id, [{ kind: 'set', sheet: 'S', addr, input }], addr, 'ana');
    const cr = await wf.openChangeRequest(draft.id, addr, '', ['vp'], 'ana');
    wf.review(cr.id, 'approved', '', 'vp', wf.draft(wf.cr(cr.id).draftId).headVersionId);
    crs.push(cr);
  }
  await wf.merge(crs[0].id, {}, 'vp');
  return { wf, cr: crs[1], crs };
}

const FAILED = {
  key: 'xlsx.nothing-lost',
  name: 'Nothing is lost in writing',
  status: 'failed',
  summary: 'This version does not have 1 chart that the version before has.',
  findings: [],
};

it('runs on Main and the written merge, and records that it passed', async () => {
  const { wf, cr } = await secondOfTwo();
  expect((await wf.mergeChecks(cr.id)).map((c) => [c.key, c.status])).toEqual([
    ['xlsx.nothing-lost', 'passed'],
  ]);
  expect((await wf.allBlockers(cr.id)).blockers).toEqual([]);
  await wf.merge(cr.id, {}, 'vp');
  const record = s.db.merges.latest(cr.id);
  expect(JSON.parse(record?.mergeChecks ?? '[]')).toEqual([
    expect.objectContaining({ key: 'xlsx.nothing-lost', status: 'passed' }),
  ]);
  const pack = await buildEvidence(wf, cr.id, 'vp');
  expect(pack.merge).toMatchObject({ lost: [], notRecalculated: [] });
  expect(pack.merge?.checksAtMerge).toEqual([
    expect.objectContaining({ check: 'Nothing is lost in writing', result: 'passed' }),
  ]);
});

/** The merge-time check fails. */
const fail: Patch = (name, v) => (name === 'mergeChecks' ? { ...v, outcomes: [FAILED] } : v);

it('blocks the merge when it fails and checks are required', async () => {
  const { wf, cr } = await secondOfTwo(fail);
  expect((await wf.allBlockers(cr.id)).blockers).toEqual([
    expect.stringMatching(/Nothing is lost in writing.*failed when merged.*1 chart/),
  ]);
  await expect(wf.merge(cr.id, {}, 'vp')).rejects.toMatchObject({
    status: 409,
    extra: { reason: 'merge_blocked' },
  });
});

it('does not block when checks are not required, and keeps what was lost', async () => {
  const lossy: Patch = (name, v) => {
    if (name === 'mergeChecks') return { ...v, outcomes: [FAILED] };
    if (name === 'writeMerge') return { ...v, lost: ['1 chart'], notRecalculated: ['S!C1'] };
    return v;
  };
  const { wf, cr } = await secondOfTwo(lossy, false);
  await wf.merge(cr.id, {}, 'vp');
  const record = s.db.merges.latest(cr.id);
  expect(JSON.parse(record?.lost ?? '[]')).toEqual(['1 chart']);
  expect(JSON.parse(record?.notRecalculated ?? '[]')).toEqual(['S!C1']);
  const pack = await buildEvidence(wf, cr.id, 'vp');
  expect(pack.merge).toMatchObject({ lost: ['1 chart'], notRecalculated: ['S!C1'] });
  expect(pack.merge?.checksAtMerge).toEqual([
    expect.objectContaining({ result: 'failed', summary: FAILED.summary }),
  ]);
});

it('keeps and shows what the merge did not carry, as it does what was lost', async () => {
  const NOT_CARRIED = ['Fill of S!B1 (Main)', 'Column width of S!C (the draft)'];
  const uncarried: Patch = (name, v) => {
    if (name === 'selfCheck') return { ...v, notCarried: NOT_CARRIED };
    if (name === 'writeMerge')
      return { ...v, check: { ...(v.check as object), notCarried: NOT_CARRIED } };
    return v;
  };
  const { wf, cr } = await secondOfTwo(uncarried, false);
  // before merging: not known until the merged file is checked, which it never starts itself
  expect(await wf.plannedNotCarried(cr.id)).toBeNull();
  // the preview checks it (the blockers), then says it
  await wf.allBlockers(cr.id, {});
  expect(await wf.plannedNotCarried(cr.id)).toEqual({
    notCarried: NOT_CARRIED,
    notCarriedCount: 2,
  });
  await wf.merge(cr.id, {}, 'vp');
  // the merge record keeps it beside what was lost
  const record = s.db.merges.latest(cr.id);
  expect(JSON.parse(record?.notCarried ?? 'null')).toEqual({
    notCarried: NOT_CARRIED,
    notCarriedCount: 2,
  });
  // the change request's page and the evidence pack show it
  expect(mergeRecordOf(wf, cr.id)).toMatchObject({ notCarried: NOT_CARRIED, notCarriedCount: 2 });
  const pack = await buildEvidence(wf, cr.id, 'vp');
  expect(pack.merge).toMatchObject({ notCarried: NOT_CARRIED });
});

it('keeps an empty list when the merge left nothing behind', async () => {
  const { wf, cr } = await secondOfTwo();
  await wf.merge(cr.id, {}, 'vp');
  expect(mergeRecordOf(wf, cr.id)).toMatchObject({ notCarried: [], notCarriedCount: 0 });
  expect((await buildEvidence(wf, cr.id, 'vp')).merge).toMatchObject({ notCarried: [] });
});

it('shows on the request page what the merge would not carry, once the merged file is checked', async () => {
  const NOT_CARRIED = ['Fill of S!B1 (Main)'];
  const uncarried: Patch = (name, v) =>
    name === 'selfCheck' ? { ...v, notCarried: NOT_CARRIED } : v;
  const { wf, cr } = await secondOfTwo(uncarried, false);
  const server = await startTestServer({ ...s, wf });
  try {
    s.db.users.insertAccount({
      id: 'reader',
      name: 'Reader',
      title: '',
      team: '',
      initials: 'R',
      color: '#000',
      email: 'reader@example.com',
      role: 'member',
      passwordHash: await s.identity.passwords.hash('a long password'),
    });
    s.db.members.put(wf.cr(cr.id).workspaceId, 'reader', 'owner');
    const reader = new ApiClient(server);
    await reader.call('POST', '/auth/sign-in', {
      json: { email: 'reader@example.com', password: 'a long password' },
    });
    const page = async () => {
      const reply = await reader.call('GET', `/change-requests/${cr.id}`);
      expect(reply.status, JSON.stringify(reply.json)).toBe(200);
      return reply.json as { notCarried?: string[]; checkingMergedFile: boolean };
    };
    // the page checks the merged file (its blockers) and says what that check found, as the
    // merge page does
    const open = await page();
    expect(open.checkingMergedFile).toBe(false);
    expect(open.notCarried).toEqual(NOT_CARRIED);
    // merged, the merge record says it; the page has no preview of its own
    await wf.merge(cr.id, {}, 'vp');
    const merged = await page();
    expect('notCarried' in merged).toBe(false);
  } finally {
    await server.close();
  }
});

/** Someone allowed to read the change request, signed in to a server on `wf`. */
async function readerOf(wf: Workflow, crId: number) {
  const server = await startTestServer({ ...s, wf });
  s.db.users.insertAccount({
    id: 'reader',
    name: 'Reader',
    title: '',
    team: '',
    initials: 'R',
    color: '#000',
    email: 'reader@example.com',
    role: 'member',
    passwordHash: await s.identity.passwords.hash('a long password'),
  });
  s.db.members.put(wf.cr(crId).workspaceId, 'reader', 'owner');
  const reader = new ApiClient(server);
  await reader.call('POST', '/auth/sign-in', {
    json: { email: 'reader@example.com', password: 'a long password' },
  });
  return { server, reader };
}

/** A list of what was not carried as no merge should make: long, with one entry far too long. */
const HUGE = [
  'x'.repeat(200_000),
  ...Array.from({ length: 20_000 }, (_, i) => `${i} ${'y'.repeat(400)}`),
];

/** The engine, saying it did not carry HUGE. */
const huge: Patch = (name, v) => {
  if (name === 'selfCheck') return { ...v, notCarried: HUGE };
  if (name === 'writeMerge') return { ...v, check: { ...(v.check as object), notCarried: HUGE } };
  return v;
};

/** Bounded as every answer bounds it: a few entries, each short, and the count of all. */
function bounded(where: string, list: unknown, count: unknown) {
  expect(Array.isArray(list), where).toBe(true);
  const items = list as string[];
  expect(items.length, where).toBeLessThanOrEqual(NOT_CARRIED_SHOWN);
  expect(items.length, where).toBeGreaterThan(0);
  for (const item of items) expect(item.length, where).toBeLessThanOrEqual(NOT_CARRIED_ENTRY_CHARS);
  expect(count, where).toBe(HUGE.length);
}

it('stores what the merge did not carry once, and every answer carries a bounded list with the count', async () => {
  const { wf, cr } = await secondOfTwo(huge, false);
  const { server, reader } = await readerOf(wf, cr.id);
  const LIMIT = 256 * 1024;
  try {
    const page = await reader.call('GET', `/change-requests/${cr.id}`);
    expect(page.bytes.length).toBeLessThan(LIMIT);
    const open = page.json as { notCarried?: string[]; notCarriedCount?: number };
    bounded('page', open.notCarried, open.notCarriedCount);
    const preview = await reader.call('POST', `/change-requests/${cr.id}/merge-preview`, {
      json: { resolutions: {} },
    });
    expect(preview.bytes.length).toBeLessThan(LIMIT);
    const shown = preview.json as { notCarried?: string[]; notCarriedCount?: number };
    bounded('preview', shown.notCarried, shown.notCarriedCount);
    await wf.merge(cr.id, {}, 'vp');
    // stored once, bounded; the self-check kept beside it does not hold it again
    const row = s.db.merges.latest(cr.id);
    expect(row?.notCarried?.length ?? 0).toBeLessThan(64 * 1024);
    expect(row?.selfCheck ?? '').not.toContain('notCarried');
    const after = await reader.call('GET', `/change-requests/${cr.id}`);
    expect(after.bytes.length).toBeLessThan(LIMIT);
    const record = (after.json as { mergeRecord: Record<string, unknown> }).mergeRecord;
    bounded('merge record', record.notCarried, record.notCarriedCount);
    expect(record.selfCheck).not.toHaveProperty('notCarried');
    const pack = await reader.call('GET', `/change-requests/${cr.id}/evidence`, {
      headers: { 'Countersign-Acting-As': 'reader' },
    });
    expect(pack.status).toBe(200);
    expect(pack.bytes.length).toBeLessThan(LIMIT);
    const merge = (pack.json as { merge: Record<string, unknown> }).merge;
    bounded('evidence', merge.notCarried, merge.notCarriedCount);
    expect(merge.selfCheck).not.toHaveProperty('notCarried');
  } finally {
    await server.close();
  }
});

it('leaves out what a merge recorded before it was kept did not carry: not known, never none', async () => {
  const { wf, cr } = await secondOfTwo();
  await wf.merge(cr.id, {}, 'vp');
  // as a merge made before migration 16 is stored
  (s.db as unknown as { sql: { run(sql: string): void } }).sql.run(
    'UPDATE merges SET not_carried = NULL',
  );
  expect(mergeRecordOf(wf, cr.id)).not.toHaveProperty('notCarried');
  expect((await buildEvidence(wf, cr.id, 'vp')).merge).not.toHaveProperty('notCarried');
});

it('answers the request page when Main moves while it waits, and the merge on the new Main is refused', async () => {
  // the page works out the merge, then waits for the merged file; meanwhile another change is
  // merged, and merging onto the new Main is over budget. The page answers with what it knew
  let moving: (() => Promise<void>) | null = null;
  let refuseNewMain: string | null = null;
  const moved: Patch = async (name, v, args) => {
    if (name === 'selfCheck' && moving) {
      const move = moving;
      moving = null;
      await move();
    }
    const main = (args as { main?: string } | undefined)?.main;
    if (name === 'merge' && refuseNewMain && main !== undefined && main !== refuseNewMain)
      throw new Refusal('too_large', 'Merging this would take more work than a merge may.');
    return v;
  };
  const { wf, cr, crs } = await secondOfTwo(moved, false, true);
  const mainBefore = wf.version(wf.file(wf.cr(cr.id).fileId).mainVersionId);
  const { server, reader } = await readerOf(wf, cr.id);
  try {
    moving = async () => {
      refuseNewMain = mainBefore.blob;
      await wf.merge(crs[2].id, {}, 'vp');
    };
    const page = await reader.call('GET', `/change-requests/${cr.id}`);
    expect(page.status, JSON.stringify(page.json)).toBe(200);
    expect(moving).toBeNull();
  } finally {
    await server.close();
  }
});

it('answers the request page from one Main when Main moves while it waits', async () => {
  // the page works out the merge, then waits for the merged file; meanwhile another change is
  // merged. Everything the page says is of the merge it worked out: no merge onto the new Main
  let moving: (() => Promise<void>) | null = null;
  let newMain = '';
  const ontoNewMain: string[] = [];
  const moved: Patch = async (name, v, args) => {
    if (name === 'selfCheck' && moving) {
      const move = moving;
      moving = null;
      await move();
    }
    const main = (args as { main?: string } | undefined)?.main;
    if (name === 'merge' && newMain && main === newMain) ontoNewMain.push(main);
    return v;
  };
  const { wf, cr, crs } = await secondOfTwo(moved, false, true);
  const { server, reader } = await readerOf(wf, cr.id);
  try {
    moving = async () => {
      await wf.merge(crs[2].id, {}, 'vp');
      newMain = wf.version(wf.file(wf.cr(crs[2].id).fileId).mainVersionId).blob;
    };
    const page = await reader.call('GET', `/change-requests/${cr.id}`);
    expect(page.status, JSON.stringify(page.json)).toBe(200);
    expect(moving).toBeNull();
    expect(ontoNewMain).toEqual([]);
    expect((page.json as { writerPlan: unknown }).writerPlan).not.toBeNull();
  } finally {
    await server.close();
  }
});

it('judges the impact rule, the impact and the blockers of a page from the merge it worked out', async () => {
  // Main moves right after the page worked out its merge: nothing the page says after that
  // (the impact rule, the impact, what blocks the merge) may merge onto the new Main
  let moving: (() => Promise<void>) | null = null;
  let newMain = '';
  const ontoNewMain: string[] = [];
  const moved: Patch = async (name, v, args) => {
    const main = (args as { main?: string } | undefined)?.main;
    if (name === 'merge' && newMain && main === newMain) ontoNewMain.push(name);
    if (name === 'merge' && moving) {
      const move = moving;
      moving = null;
      await move();
    }
    return v;
  };
  const { wf, cr, crs } = await secondOfTwo(moved, false, true);
  const { workspaceId, fileId } = wf.cr(cr.id);
  // a key output and an impact rule, so the page judges both
  await wf.addKeyOutput(fileId, { sheet: 'S', r: 0, c: 1, label: 'Rent' }, 'ana');
  wf.updateWorkspaceSettings(workspaceId, { impactBps: 50, impactApprover: 'vp' });
  const { server, reader } = await readerOf(wf, cr.id);
  try {
    moving = async () => {
      await wf.merge(crs[2].id, {}, 'vp');
      newMain = wf.version(wf.file(fileId).mainVersionId).blob;
    };
    const page = await reader.call('GET', `/change-requests/${cr.id}`);
    expect(page.status, JSON.stringify(page.json)).toBe(200);
    expect(moving).toBeNull();
    expect(newMain).not.toBe('');
    expect(ontoNewMain).toEqual([]);
    expect(page.json).toMatchObject({ rule: { applies: true }, impact: { mode: 'merge' } });
  } finally {
    await server.close();
  }
});

it('judges everything a merge preview says from the merge it worked out', async () => {
  // Main moves right after the preview worked out its merge: nothing the preview says after that
  // (the impact, what blocks the merge, the checks at merge time, the writer, the interactions)
  // may merge onto the new Main
  let moving: (() => Promise<void>) | null = null;
  let newMain = '';
  const ontoNewMain: string[] = [];
  const moved: Patch = async (name, v, args) => {
    const main = (args as { main?: string } | undefined)?.main;
    if (name === 'merge' && newMain && main === newMain) ontoNewMain.push(name);
    if (name === 'merge' && moving) {
      const move = moving;
      moving = null;
      await move();
    }
    return v;
  };
  const { wf, cr, crs } = await secondOfTwo(moved, true, true);
  const { workspaceId, fileId } = wf.cr(cr.id);
  await wf.addKeyOutput(fileId, { sheet: 'S', r: 0, c: 1, label: 'Rent' }, 'ana');
  wf.updateWorkspaceSettings(workspaceId, { impactBps: 50, impactApprover: 'vp' });
  const { server, reader } = await readerOf(wf, cr.id);
  try {
    moving = async () => {
      await wf.merge(crs[2].id, {}, 'vp');
      newMain = wf.version(wf.file(fileId).mainVersionId).blob;
    };
    const preview = await reader.call('POST', `/change-requests/${cr.id}/merge-preview`, {
      json: { resolutions: {} },
    });
    expect(preview.status, JSON.stringify(preview.json)).toBe(200);
    expect(moving).toBeNull();
    expect(newMain).not.toBe('');
    expect(ontoNewMain).toEqual([]);
    expect(preview.json).toMatchObject({ rule: { applies: true }, impact: { mode: 'merge' } });
  } finally {
    await server.close();
  }
});

it('carries the engine’s total of what the merge did not carry, not the number of its entries', async () => {
  // the engine names some of what it did not carry and counts all of it (`notCarriedCount`)
  const named = ['Fill of S!B1 (Main)', 'Note on S!C2 (Main)', 'Rule on S!D1:D9 (Main)'];
  const counted: Patch = (name, v) => {
    if (name === 'selfCheck') return { ...v, notCarried: named, notCarriedCount: 122 };
    if (name === 'writeMerge')
      return { ...v, check: { ...(v.check as object), notCarried: named, notCarriedCount: 122 } };
    return v;
  };
  const { wf, cr } = await secondOfTwo(counted, false);
  const { server, reader } = await readerOf(wf, cr.id);
  const total = (where: string, held: { notCarried?: unknown; notCarriedCount?: unknown }) =>
    expect({ list: held.notCarried, count: held.notCarriedCount }, where).toEqual({
      list: named,
      count: 122,
    });
  try {
    total('page', (await reader.call('GET', `/change-requests/${cr.id}`)).json as object);
    total(
      'preview',
      (
        await reader.call('POST', `/change-requests/${cr.id}/merge-preview`, {
          json: { resolutions: {} },
        })
      ).json as object,
    );
    await wf.merge(cr.id, {}, 'vp');
    expect(s.db.merges.latest(cr.id)?.selfCheck ?? '').not.toContain('notCarried');
    const after = (await reader.call('GET', `/change-requests/${cr.id}`)).json as {
      mergeRecord: object;
    };
    total('merge record', after.mergeRecord);
    expect(after.mergeRecord).not.toHaveProperty('selfCheck.notCarriedCount');
    const pack = await reader.call('GET', `/change-requests/${cr.id}/evidence`, {
      headers: { 'Countersign-Acting-As': 'reader' },
    });
    total('evidence', (pack.json as { merge: object }).merge);
  } finally {
    await server.close();
  }
});
