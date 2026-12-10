/**
 * Every kind of conflict the engine reports goes through the same doors: the
 * resolutions body, the merge plan, the stored merge record and the evidence
 * pack. The engine takes any decision it is given, and an undecided conflict
 * as Main's; the workflow takes only an option the conflict offers, and
 * merges nothing while a conflict of any kind is undecided.
 */
import { readFileSync } from 'node:fs';
import { afterEach, beforeEach, describe, expect, it } from 'vitest';
import { buildEvidence } from '../../src/server/evidence';
import { makeXlsx } from '../helpers';
import { addPeople, openTestServices, type TestServices } from './harness';

let s: TestServices;
let wsId = 0;

beforeEach(() => {
  s = openTestServices();
  addPeople(s, [
    ['ana', 'Ana', 'Analyst'],
    ['vp', 'Vera', 'VP'],
  ]);
  wsId = s.wf.createWorkspace('T', '', { members: { ana: 'owner', vp: 'reviewer' } }).id;
});
afterEach(() => s.close());

/** Two drafts that both replace the same rows (or paragraph) differently; the first is merged. */
async function replaced(kind: 'xlsx' | 'docx') {
  const bytes =
    kind === 'xlsx'
      ? await makeXlsx({
          S: [
            ['a', 1],
            ['b', 2],
            ['c', 3],
          ],
        })
      : readFileSync('examples/Office Lease - as sent to tenant.docx');
  const file = await s.wf.addFile(wsId, kind === 'xlsx' ? 'M.xlsx' : 'L.docx', bytes, 'ana');
  const side = async (text: string) => {
    const d = s.wf.startDraft(file.id, text, 'ana');
    if (kind === 'xlsx')
      await s.wf.editDraft(
        d.id,
        [
          { kind: 'deleteRow', sheet: 'S', row: 2 },
          { kind: 'insertRow', sheet: 'S', row: 2 },
          { kind: 'set', sheet: 'S', addr: 'A2', input: text },
        ],
        text,
        'ana',
      );
    else await s.wf.editDocDraft(d.id, [{ index: 1, text }], text, 'ana');
    return d;
  };
  const main = await side('Main wording of the second part.');
  const branch = await side('Branch wording, quite different.');
  const mcr = await s.wf.openChangeRequest(main.id, 'main', '', ['vp'], 'ana');
  s.wf.review(mcr.id, 'approved', '', 'vp', s.wf.draft(s.wf.cr(mcr.id).draftId).headVersionId);
  await s.wf.merge(mcr.id, {}, 'ana');
  const cr = await s.wf.openChangeRequest(branch.id, 'branch', '', ['vp'], 'ana');
  s.wf.review(cr.id, 'approved', '', 'vp', s.wf.draft(s.wf.cr(cr.id).draftId).headVersionId);
  const [conflict] = (await s.wf.computeMerge(cr.id)).conflicts;
  return { file, cr, conflict };
}

describe.each([
  ['xlsx', 'row-replace'],
  ['docx', 'paragraph-replace'],
] as const)('a %s conflict of kind %s', (kind, conflictKind) => {
  it('offers Main and the draft, and blocks the merge until decided', async () => {
    const { cr, conflict, file } = await replaced(kind);
    expect(conflict).toMatchObject({ kind: conflictKind, allowCustom: false });
    expect(conflict.options.map((o) => o.key)).toEqual(['main', 'branch']);
    const main = s.wf.file(file.id).mainVersionId;
    await expect(s.wf.merge(cr.id, {}, 'ana')).rejects.toMatchObject({ status: 409 });
    expect(s.wf.file(file.id).mainVersionId).toBe(main);
  });

  it('refuses a decision the conflict does not offer', async () => {
    const { cr, conflict, file } = await replaced(kind);
    const main = s.wf.file(file.id).mainVersionId;
    for (const decision of ['base', 'keep', 'custom:my own words', 'anything'])
      await expect(
        s.wf.merge(cr.id, { [conflict.id]: decision }, 'ana'),
        decision,
      ).rejects.toMatchObject({
        status: 400,
        extra: { fields: [{ path: `resolutions.${conflict.id}` }] },
      });
    await expect(s.wf.computeMerge(cr.id, { [conflict.id]: 'base' })).rejects.toMatchObject({
      status: 400,
    });
    expect(s.wf.file(file.id).mainVersionId).toBe(main);
  });
});

/** Merge with the draft's side and find the decision in the merge record and the evidence. */
async function mergedWithBranch(kind: 'xlsx' | 'docx', conflictKind: string) {
  const { cr, conflict } = await replaced(kind);
  await s.wf.merge(cr.id, { [conflict.id]: 'branch' }, 'ana');
  const record = s.db.merges.latest(cr.id);
  expect(JSON.parse(record?.decisions ?? '[]')).toEqual([
    expect.objectContaining({ id: conflict.id, kind: conflictKind, choice: 'branch' }),
  ]);
  const pack = await buildEvidence(s.wf, cr.id, 'ana');
  expect(pack.conflicts).toEqual([
    expect.objectContaining({ kind: conflictKind, decision: 'branch' }),
  ]);
}

it('merges a paragraph-replace decision, and records it in the merge and the evidence', () =>
  mergedWithBranch('docx', 'paragraph-replace'));

it('merges a row-replace decision, and records it in the merge and the evidence', () =>
  mergedWithBranch('xlsx', 'row-replace'));
