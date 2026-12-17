/**
 * The evidence says which option decided each conflict in the option's own words, as the card
 * showed it ("Where the draft moved it"), not only by its key: the web's words for a key cannot
 * tell two options apart that the engine named differently. A typed value has no option, so no
 * label; a pack made before labels were kept has none either.
 */
import { afterAll, beforeAll, expect, it } from 'vitest';
import { buildEvidence, decidedConflictOf } from '../../src/server/evidence';
import { makeXlsx } from '../helpers';
import { openTestServices, type TestServices } from './harness';

let s: TestServices;

beforeAll(() => {
  s = openTestServices();
  for (const id of ['ana', 'vp'])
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

afterAll(() => s.close());

/** two rows, each with one cell both sides change */
const book = (n: number) =>
  makeXlsx({
    S: [
      [n, 'Rent', 'monthly', 'due on the first'],
      ['Fees', n, 'yearly', 'due in March'],
    ],
  });

it('keeps the chosen option’s label with each decision, and none for a typed value', async () => {
  const ws = s.wf.createWorkspace('W', '', {
    requireChecks: false,
    members: { ana: 'owner', vp: 'owner' },
  }).id;
  const file = await s.wf.addFile(ws, 'Book.xlsx', await book(1), 'ana');
  const mine = s.wf.startDraft(file.id, 'mine', 'ana');
  const theirs = s.wf.startDraft(file.id, 'theirs', 'ana');
  await s.wf.addDraftVersion(theirs.id, await book(2), 'm', 'ana', 'upload');
  const first = await s.wf.openChangeRequest(theirs.id, 'theirs', '', [], 'ana');
  s.wf.review(first.id, 'approved', '', 'vp', s.wf.draft(theirs.id).headVersionId);
  await s.wf.merge(first.id, {}, 'vp');
  await s.wf.addDraftVersion(mine.id, await book(3), 'd', 'ana', 'upload');
  const cr = await s.wf.openChangeRequest(mine.id, 'mine', '', [], 'ana');
  s.wf.review(cr.id, 'approved', '', 'vp', s.wf.draft(mine.id).headVersionId);
  const conflicts = (await s.wf.computeMerge(cr.id)).conflicts;
  expect(conflicts).toHaveLength(2);
  const [byOption, typed] = conflicts;
  const shown = byOption.options.find((o) => o.key === 'branch')?.label;
  expect(shown).toBeTruthy();
  await s.wf.merge(cr.id, { [byOption.id]: 'branch', [typed.id]: 'custom:9' }, 'vp');

  const pack = await buildEvidence(s.wf, cr.id, 'vp');
  const inPack = Object.fromEntries(pack.conflicts.map((c) => [c.id, c]));
  expect(inPack[byOption.id]).toMatchObject({ decision: 'branch', decisionLabel: shown });
  expect(inPack[typed.id].decision).toBe('custom:9');
  expect(inPack[typed.id]).not.toHaveProperty('decisionLabel');
  // the conflict read whole says the same
  expect(decidedConflictOf(s.wf, cr.id, byOption.id)?.decisionLabel).toBe(shown);
});
