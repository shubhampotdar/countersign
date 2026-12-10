/**
 * A draft change the merge could not carry (both sides changed a sheet's page
 * margins, differently): the patch writer keeps Main's and names the draft's
 * in `lost`, with no rebuild. The merge record, the merge-time "Nothing is
 * lost in writing" check, the blocker and the evidence pack all say so, and
 * nothing says the file was rebuilt.
 */
import { afterEach, beforeEach, expect, it } from 'vitest';
import { buildEvidence } from '../../src/server/evidence';
import JSZip from 'jszip';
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

/** One sheet, S1, with A1 = `a` and a left page margin of `left`. */
async function book(a: number, left: number): Promise<Buffer> {
  const zip = await JSZip.loadAsync(await makeXlsx({ S1: [[a], [2]] }));
  const name = 'xl/worksheets/sheet1.xml';
  const sheet = (await zip.file(name)?.async('string')) ?? '';
  zip.file(name, sheet.replace(/<pageMargins left="[^"]*"/, `<pageMargins left="${left}"`));
  return zip.generateAsync({ type: 'nodebuffer' });
}

const LOST =
  'The draft’s change to the page margins on “S1”, which Main also changed: Main’s is kept.';

/** Main changes A1 and the margins; a draft started before that changes the margins differently. */
async function bothChangedMargins(): Promise<number> {
  const file = await s.wf.addFile(wsId, 'Book.xlsx', await book(1, 0.7), 'ana');
  const first = s.wf.startDraft(file.id, 'main side', 'ana');
  const second = s.wf.startDraft(file.id, 'draft side', 'ana');
  await s.wf.addDraftVersion(first.id, await book(5, 0.5), 'margins', 'ana', 'upload');
  await s.wf.addDraftVersion(second.id, await book(1, 0.25), 'margins', 'ana', 'upload');
  const one = await s.wf.openChangeRequest(first.id, 'main side', '', ['vp'], 'ana');
  s.wf.review(one.id, 'approved', '', 'vp', s.wf.draft(first.id).headVersionId);
  await s.wf.merge(one.id, {}, 'ana');
  const two = await s.wf.openChangeRequest(second.id, 'draft side', '', ['vp'], 'ana');
  s.wf.review(two.id, 'approved', '', 'vp', s.wf.draft(second.id).headVersionId);
  return two.id;
}

it('blocks the merge, saying what the merge could not carry, where checks are required', async () => {
  const crId = await bothChangedMargins();
  expect(await s.wf.plannedWriter(crId, {})).toMatchObject({ writer: 'patch' });
  const { blockers } = await s.wf.allBlockers(crId);
  const blocker = blockers.find((b) => b.includes('Nothing is lost in writing'));
  expect(blocker).toMatch(/failed when merged/);
  expect(blocker).not.toMatch(/rebuil/i);
  const [check] = await s.wf.mergeChecks(crId, {});
  expect(check?.findings.map((f) => f.message)).toContain(LOST);
  await expect(s.wf.merge(crId, {}, 'ana')).rejects.toThrow(/Nothing is lost in writing/);
});

it('records it, and the evidence names it without saying the file was rebuilt', async () => {
  const crId = await bothChangedMargins();
  s.wf.updateWorkspaceSettings(wsId, { requireChecks: false });
  await s.wf.merge(crId, {}, 'ana');
  const record = s.db.merges.latest(crId);
  expect(record?.writer).toBe('patch');
  expect(JSON.parse(record?.lost ?? '[]')).toEqual([LOST]);
  const evidence = await buildEvidence(s.wf, crId, 'ana');
  expect(evidence.merge?.lost).toEqual([LOST]);
  expect(evidence.merge?.writer).not.toMatch(/rebuil/i);
  expect(evidence.merge?.checksAtMerge).toEqual([
    expect.objectContaining({ check: 'Nothing is lost in writing', result: 'failed' }),
  ]);
  expect(JSON.stringify(evidence.merge)).not.toMatch(/rebuil/i);
});

it('does not call a merge rebuilt when how it was written was not recorded', async () => {
  const crId = await bothChangedMargins();
  s.wf.updateWorkspaceSettings(wsId, { requireChecks: false });
  await s.wf.merge(crId, {}, 'ana');
  const succeeded = s.db.merges.succeeded.bind(s.db.merges);
  s.db.merges.succeeded = (id) => {
    const row = succeeded(id);
    return row && { ...row, writer: null };
  };
  const evidence = await buildEvidence(s.wf, crId, 'ana');
  expect(evidence.merge?.writer).toBe('not recorded');
});
