/**
 * Two merges can write the very same bytes and still be different merges: one kept Main's
 * version of something the draft also changed (its verdict says so), the other had nothing to
 * keep. The verdict of one is never the answer for the other, in whichever order they are
 * worked out, and the merged version, read later as a plain file, carries no merge's verdict.
 */
import ExcelJS from 'exceljs';
import { afterEach, beforeEach, expect, it, vi } from 'vitest';
import { type MergeKey, mergeId, ModelStore } from '../../src/server/work/tasks/context';
import { engineFor } from '../../src/engine';
import { openTestServices, PATIENT_TEST_MS, type TestServices } from './harness';

let s: TestServices;

beforeEach(() => {
  s = openTestServices();
  for (const id of ['ana', 'una'])
    s.db.users.insertAccount({
      id,
      name: id,
      title: '',
      team: '',
      initials: id[0],
      color: '#000',
      email: `${id}@example.com`,
      role: 'member',
      passwordHash: null,
    });
});

afterEach(() => s.close(), PATIENT_TEST_MS);

/** A workbook whose bytes depend only on what is given: its title, the rent, and a fixed time. */
async function book(title: string, rent: number): Promise<Buffer> {
  const wb = new ExcelJS.Workbook();
  wb.created = wb.modified = new Date(Date.UTC(2026, 11, 15, 18, 28, 0));
  wb.title = title;
  const sheet = wb.addWorksheet('Rent');
  sheet.getCell('A1').value = 'Base rent';
  sheet.getCell('B1').value = rent;
  sheet.getCell('B2').value = { formula: 'B1*2', result: rent * 2 };
  return Buffer.from(await wb.xlsx.writeBuffer());
}

/**
 * Main renames the workbook; A renames it too, B does not; both change the rent alike. Merged,
 * both are Main's title and the new rent, the same bytes, but A's merge kept Main's title over
 * A's.
 */
async function twoMerges() {
  const ws = s.wf.createWorkspace('W', '', {
    requireChecks: false,
    members: { ana: 'owner', una: 'owner' },
  }).id;
  const file = await s.wf.addFile(ws, 'Rent.xlsx', await book('Rent', 1000), 'ana');
  const crOf = async (name: string, bytes: Buffer, by: string, reviewer: string) => {
    const draft = s.wf.startDraft(file.id, name, by);
    await s.wf.addDraftVersion(draft.id, bytes, name, by, 'upload');
    const cr = await s.wf.openChangeRequest(draft.id, name, '', [], by);
    s.wf.review(cr.id, 'approved', '', reviewer, s.wf.draft(draft.id).headVersionId);
    return cr.id;
  };
  const a = s.wf.startDraft(file.id, 'A', 'ana');
  const b = s.wf.startDraft(file.id, 'B', 'ana');
  await s.wf.merge(await crOf('main', await book('Rent (Main)', 1000), 'una', 'ana'), {}, 'ana');
  const opened: Record<'A' | 'B', number> = { A: 0, B: 0 };
  for (const [name, draft, title] of [
    ['A', a, 'Rent (draft)'],
    ['B', b, 'Rent'],
  ] as const) {
    await s.wf.addDraftVersion(draft.id, await book(title, 1100), name, 'ana', 'upload');
    const cr = await s.wf.openChangeRequest(draft.id, name, '', [], 'ana');
    s.wf.review(cr.id, 'approved', '', 'una', s.wf.draft(draft.id).headVersionId);
    opened[name] = cr.id;
  }
  return opened;
}

const nothingLost = async (crId: number) =>
  (await s.wf.mergeChecks(crId, {})).find((c) => c.key === 'xlsx.nothing-lost');

for (const order of [
  ['A', 'B'],
  ['B', 'A'],
] as const)
  it(
    `gives each merge its own verdict, ${order.join(' then ')}`,
    async () => {
      const crs = await twoMerges();
      const planA = await s.wf.computeMerge(crs.A);
      const planB = await s.wf.computeMerge(crs.B);
      const found: Record<string, Awaited<ReturnType<typeof nothingLost>>> = {};
      for (const name of order) found[name] = await nothingLost(crs[name]);
      // the same bytes, worked out as two merges
      const written = await Promise.all(
        [planA.key, planB.key].map(async (key) => {
          if (!key) throw new Error('Main has not moved: nothing to merge');
          return (await s.engine.run('writeMerge', key)).blob;
        }),
      );
      expect(written[0]).not.toBeNull();
      expect(written[0]).toBe(written[1]);
      // A's merge kept Main's title over A's: it says so; B's had nothing to keep
      expect(found.A?.findings.map((f) => f.message).join(' ')).toMatch(/Main’s is kept/);
      expect(found.B?.findings ?? []).toEqual([]);
    },
    PATIENT_TEST_MS,
  );

it(
  'reads the merged version later as the plain file it is, with no merge’s verdict',
  async () => {
    const crs = await twoMerges();
    // A is merged: its merge's verdict is on its own read-back, and Main is now that file
    const merged = await s.wf.merge(crs.A, {}, 'una').catch((error: unknown) => error);
    expect(merged, String(merged)).toHaveProperty('blob');
    const blob = (merged as { blob: string }).blob;
    // a check of Main's version as a plain file: the model the merge wrote is not what it reads
    const { outcomes } = await s.engine.run('checks', { kind: 'xlsx', base: blob, head: blob });
    const at = engineFor('xlsx').checks.findIndex((c) => c.key === 'xlsx.nothing-lost');
    expect(outcomes[at].findings).toEqual([]);
  },
  PATIENT_TEST_MS,
);

it(
  'keeps a merge’s verdict when its result is dropped from the cache between writing and checking',
  async () => {
    const crs = await twoMerges();
    // every merge result asked for is worked out afresh, as after an eviction
    const merged = ModelStore.prototype.merged;
    const spy = vi.spyOn(ModelStore.prototype, 'merged').mockImplementation(function (
      this: ModelStore,
      key: MergeKey,
    ) {
      (this as unknown as { cache: { delete(key: string): void } }).cache.delete(
        `merge:${mergeId(key)}`,
      );
      return merged.call(this, key);
    });
    try {
      const found = await nothingLost(crs.A);
      expect(spy).toHaveBeenCalled();
      // the file A's merge wrote is checked with the verdict of the merge that wrote it
      expect(found?.findings.map((f) => f.message).join(' ')).toMatch(/Main’s is kept/);
    } finally {
      spy.mockRestore();
    }
  },
  PATIENT_TEST_MS,
);
