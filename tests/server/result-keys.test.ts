/**
 * The engine's results are kept by what they were worked out from (results.ts,
 * and the worker's own models.memo by mergeId): the files by content hash and
 * their cells not recalculated, the decisions, and the workspace's choice to
 * combine edits to different sentences. Whatever changes the answer is in the key,
 * so a result worked out for other decisions or the other choice is never
 * given; and the same merge, of the same bytes, is worked out once wherever it
 * is asked for, in any workspace.
 *
 * The engine's own version is not in the key: these results are kept in
 * memory only, and a new engine is a restart, which starts with none.
 */
import { readFileSync } from 'node:fs';
import { afterAll, beforeAll, expect, it, vi } from 'vitest';
import { parseDocx } from '../../src/engine/docx/parse';
import { makeXlsx } from '../helpers';
import { addPeople, openTestServices, PATIENT_TEST_MS, type TestServices } from './harness';

let s: TestServices;

beforeAll(() => {
  s = openTestServices();
  addPeople(s, [
    ['ana', 'Ana', 'Analyst'],
    ['una', 'Una', 'Owner'],
  ]);
});
afterAll(() => s.close());

const LEASE = readFileSync('examples/Office Lease - as sent to tenant.docx');

/** How many times the engine was asked for `task` since `spy` began. */
const runsOf = (spy: { mock: { calls: unknown[][] } }, task: string): number =>
  spy.mock.calls.filter(([name]) => name === task).length;

/** A request whose draft and Main changed different sentences of one lease paragraph. */
async function wordsApart(workspace: string) {
  const ws = s.wf.createWorkspace(workspace, '', { members: { ana: 'owner', una: 'owner' } }).id;
  const file = await s.wf.addFile(ws, 'Lease.docx', LEASE, 'ana');
  const blocks = (await parseDocx(LEASE)).blocks;
  // a paragraph of two sentences or more: the first word and the last are edits to different
  // sentences, which the engine combines (one sentence edited twice is asked about)
  const at = blocks.findIndex(
    (b) => b.kind === 'p' && b.text.split(' ').length >= 12 && b.text.includes('. '),
  );
  const words = blocks[at].text.split(' ');
  const theirs = s.wf.startDraft(file.id, 'theirs', 'una');
  const mine = s.wf.startDraft(file.id, 'mine', 'ana');
  const firstly = ['Firstly', ...words.slice(1)].join(' ');
  await s.wf.editDocDraft(theirs.id, [{ index: at, text: firstly }], 'Main', 'una');
  const first = await s.wf.openChangeRequest(theirs.id, 'first', '', ['ana'], 'una');
  s.wf.review(first.id, 'approved', '', 'ana', s.wf.draft(theirs.id).headVersionId);
  await s.wf.merge(first.id, {}, 'ana');
  const lastly = [...words.slice(0, -1), 'lastly.'].join(' ');
  await s.wf.editDocDraft(mine.id, [{ index: at, text: lastly }], 'Mine', 'ana');
  const cr = await s.wf.openChangeRequest(mine.id, 'second', '', ['una'], 'ana');
  return { ws, cr };
}

/** The workspace's choice to combine word edits, set as its owner would. */
function combine(ws: number, combineWords: boolean): void {
  const rules = s.db.workspaces.get(ws);
  if (!rules) throw new Error('No such workspace');
  expect(s.db.workspaces.setRules(ws, { ...rules, combineWords })).toBe(true);
}

it(
  'keeps a document merge combined and one asked about apart, for the same files',
  async () => {
    const { ws, cr } = await wordsApart('Words');
    const run = vi.spyOn(s.engine, 'run');
    try {
      // combined (the default): no conflict
      expect((await s.wf.computeMerge(cr.id, {})).conflicts).toEqual([]);
      // the same files, the other choice: the merge is worked out again, and asks
      combine(ws, false);
      const apart = await s.wf.computeMerge(cr.id, {});
      expect(apart.conflicts.length).toBeGreaterThan(0);
      expect(apart.key?.combineWords).toBe(false);
      const merges = runsOf(run, 'merge');
      expect(merges).toBeGreaterThanOrEqual(2);
      // back again: each answer is still its own, and neither is worked out a second time
      combine(ws, true);
      expect((await s.wf.computeMerge(cr.id, {})).conflicts).toEqual([]);
      combine(ws, false);
      expect((await s.wf.computeMerge(cr.id, {})).conflicts).toHaveLength(apart.conflicts.length);
      expect(runsOf(run, 'merge')).toBe(merges);
    } finally {
      run.mockRestore();
    }
  },
  PATIENT_TEST_MS,
);

it(
  'checks the merged file of each set of decisions, and the same merge once wherever it is asked',
  async () => {
    const book = await makeXlsx({ S: [[1, 2]] });
    /** two requests on one workbook that both change A1: the second has a conflict to decide */
    const conflicted = async (workspace: string) => {
      const ws = s.wf.createWorkspace(workspace, '', { members: { ana: 'owner', una: 'owner' } });
      const file = await s.wf.addFile(ws.id, 'Book.xlsx', book, 'ana');
      const crs = [];
      for (const input of ['10', '20']) {
        const draft = s.wf.startDraft(file.id, input, 'ana');
        await s.wf.editDraft(
          draft.id,
          [{ kind: 'set', sheet: 'S', addr: 'A1', input }],
          input,
          'ana',
        );
        const made = await s.wf.openChangeRequest(draft.id, input, '', ['una'], 'ana');
        s.wf.review(made.id, 'approved', '', 'una', s.wf.draft(made.draftId).headVersionId);
        crs.push(made);
      }
      await s.wf.merge(crs[0].id, {}, 'una');
      const [conflict] = (await s.wf.computeMerge(crs[1].id, {})).conflicts;
      return { cr: crs[1], decide: (value: string) => ({ [conflict.id]: `custom:${value}` }) };
    };
    const here = await conflicted('Decisions');
    const run = vi.spyOn(s.engine, 'run');
    try {
      const checked = () => runsOf(run, 'selfCheck');
      await s.wf.allBlockers(here.cr.id, here.decide('7'));
      expect(checked()).toBe(1);
      // other decisions are another merged file, checked on its own
      await s.wf.allBlockers(here.cr.id, here.decide('8'));
      expect(checked()).toBe(2);
      // the same decisions again: what was found is given, not worked out again
      await s.wf.allBlockers(here.cr.id, here.decide('7'));
      expect(checked()).toBe(2);
      // the same bytes and decisions in another workspace are the same merge: found once, for both.
      // (So a test that means to watch a check run starts from bytes no other test has.)
      const there = await conflicted('Elsewhere');
      await s.wf.allBlockers(there.cr.id, there.decide('7'));
      expect(checked()).toBe(2);
    } finally {
      run.mockRestore();
    }
  },
  PATIENT_TEST_MS,
);
