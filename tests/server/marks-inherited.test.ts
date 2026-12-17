/**
 * A formula the app wrote without recalculating stays marked until evidence
 * clears it (the third review's must-fix 1). A version stored without the
 * engine's write info (an upload, a returned or placed copy) inherits the
 * marks of the version it descends from. A cell's mark is dropped only when
 * its formula or stored value differs from the parent's, or when the file no
 * longer asks to be recalculated on opening (the engine writes
 * fullCalcOnLoad; an application that recalculated and saved the file does
 * not). Main's record after a merge follows the same rule.
 */
import JSZip from 'jszip';
import { afterEach, beforeEach, expect, it, vi } from 'vitest';
import { makeXlsx } from '../helpers';
import { addPeople, openTestServices, type TestServices, PATIENT } from './harness';

let s: TestServices;
let wsId = 0;

beforeEach(() => {
  s = openTestServices();
  addPeople(s, [
    ['ana', 'Ana', 'Analyst'],
    ['ben', 'Ben', 'Reviewer'],
  ]);
  wsId = s.wf.createWorkspace('Deals', '', { members: { ana: 'owner', ben: 'reviewer' } }).id;
});
afterEach(() => s.close());

const marks = (versionId: number): string[] =>
  JSON.parse(s.wf.version(versionId).notRecalculated ?? '[]');

/** Rent with two formulas the engine cannot recalculate; a draft whose edit leaves both marked. */
async function markedDraft() {
  const book = await makeXlsx({ Rent: [[5, '=INDIRECT("A1")*2', '=INDIRECT("A1")*3']] });
  const file = await s.wf.addFile(wsId, 'Rent.xlsx', book, 'ana');
  const draft = s.wf.startDraft(file.id, 'd', 'ana');
  const v1 = await s.wf.editDraft(
    draft.id,
    [{ kind: 'set', sheet: 'Rent', addr: 'A1', input: '6' }],
    'v1',
    'ana',
  );
  expect(marks(v1.id)).toEqual(['Rent!B1', 'Rent!C1']);
  return { file, draft, v1 };
}

/** The bytes of a version, changed by `edit` on its parts. */
async function changed(
  versionId: number,
  edit: (parts: { workbook: string; sheet: string }) => { workbook: string; sheet: string },
): Promise<Buffer> {
  const zip = await JSZip.loadAsync(await s.wf.stampedDownload(versionId, 'ana'));
  const workbook = (await zip.file('xl/workbook.xml')?.async('string')) ?? '';
  const sheet = (await zip.file('xl/worksheets/sheet1.xml')?.async('string')) ?? '';
  const out = edit({ workbook, sheet });
  zip.file('xl/workbook.xml', out.workbook);
  zip.file('xl/worksheets/sheet1.xml', out.sheet);
  return zip.generateAsync({ type: 'nodebuffer' });
}

const untouched = (versionId: number) => changed(versionId, (parts) => parts);

it('keeps the marks on a returned copy nobody recalculated, and the block with them (the probe)', async () => {
  const { file, draft, v1 } = await markedDraft();
  const cr = await s.wf.openChangeRequest(draft.id, 'rent', '', ['ben'], 'ana');
  const placed = await s.wf.placeCopy(
    file.id,
    await s.wf.stampedDownload(v1.id, 'ana'),
    'Rent.xlsx',
    'ana',
  );
  const { version: v2 } = await s.wf.draftFromCopy(
    file.id,
    placed.token ?? '',
    placed.version.id,
    '',
    'returned',
    'Rent.xlsx',
    'ana',
  );
  expect(marks(v2.id)).toEqual(['Rent!B1', 'Rent!C1']);
  s.wf.review(cr.id, 'approved', '', 'ben', v2.id);
  await vi.waitFor(
    async () =>
      expect((await s.wf.allBlockers(cr.id)).blockers.join(' ')).toMatch(
        /could not run because 2 formulas were not recalculated \(Rent!B1, Rent!C1\)/,
      ),
    PATIENT,
  );
  await expect(s.wf.merge(cr.id, {}, 'ana')).rejects.toThrow(/not recalculated/);
});

it('keeps every mark on an untouched upload, three generations deep', async () => {
  const { draft, v1 } = await markedDraft();
  const v2 = await s.wf.addDraftVersion(draft.id, await untouched(v1.id), 'again', 'ana', 'upload');
  expect(marks(v2.id)).toEqual(['Rent!B1', 'Rent!C1']);
  const v3 = await s.wf.addDraftVersion(draft.id, await untouched(v2.id), 'again', 'ana', 'upload');
  expect(marks(v3.id)).toEqual(['Rent!B1', 'Rent!C1']);
});

it('clears every mark on a copy that no longer asks to be recalculated on opening', async () => {
  const { draft, v1 } = await markedDraft();
  const saved = await changed(v1.id, ({ workbook, sheet }) => ({
    workbook: workbook.replace(/\s*fullCalcOnLoad="(1|true)"/, ''),
    sheet,
  }));
  const v2 = await s.wf.addDraftVersion(draft.id, saved, 'saved in Excel', 'ana', 'upload');
  expect(marks(v2.id)).toEqual([]);
});

it('clears only the cell whose value changed while the file still asks to be recalculated', async () => {
  const { draft, v1 } = await markedDraft();
  const edited = await changed(v1.id, ({ workbook, sheet }) => ({
    workbook,
    // the written file holds no value for it; a value appears
    sheet: sheet.replace(/(<c r="B1"[^>]*><f>[^<]*<\/f>)(<v>[^<]*<\/v>)?/, '$1<v>12</v>'),
  }));
  const v2 = await s.wf.addDraftVersion(draft.id, edited, 'B1 by hand', 'ana', 'upload');
  expect(marks(v2.id)).toEqual(['Rent!C1']);
});

it('drops the mark of a cell that no longer holds a formula', async () => {
  const { draft, v1 } = await markedDraft();
  const typed = await changed(v1.id, ({ workbook, sheet }) => ({
    workbook,
    sheet: sheet.replace(/<f>INDIRECT\(&quot;A1&quot;\)\*2<\/f>/, ''),
  }));
  const v2 = await s.wf.addDraftVersion(draft.id, typed, 'typed over', 'ana', 'upload');
  expect(marks(v2.id)).toEqual(['Rent!C1']);
});

it('keeps the marks on Main after a merge that wrote the file', async () => {
  s.wf.updateWorkspaceSettings(wsId, { requireChecks: false });
  const book = await makeXlsx({ Rent: [[5, '=INDIRECT("A1")*2', 1]] });
  const file = await s.wf.addFile(wsId, 'Rent.xlsx', book, 'ana');
  const other = s.wf.startDraft(file.id, 'other', 'ana');
  const draft = s.wf.startDraft(file.id, 'd', 'ana');
  await s.wf.editDraft(
    other.id,
    [{ kind: 'set', sheet: 'Rent', addr: 'C1', input: '2' }],
    'c',
    'ana',
  );
  const first = await s.wf.openChangeRequest(other.id, 'other', '', ['ben'], 'ana');
  s.wf.review(first.id, 'approved', '', 'ben', s.wf.draft(other.id).headVersionId);
  await s.wf.merge(first.id, {}, 'ana');
  const v1 = await s.wf.editDraft(
    draft.id,
    [{ kind: 'set', sheet: 'Rent', addr: 'A1', input: '6' }],
    'a',
    'ana',
  );
  expect(marks(v1.id)).toEqual(['Rent!B1']);
  // an untouched copy in between: the marks are inherited, then carried by the merge
  const v2 = await s.wf.addDraftVersion(draft.id, await untouched(v1.id), 'copy', 'ana', 'upload');
  const cr = await s.wf.openChangeRequest(draft.id, 'rent', '', ['ben'], 'ana');
  s.wf.review(cr.id, 'approved', '', 'ben', v2.id);
  const main = await s.wf.merge(cr.id, {}, 'ana');
  expect(s.wf.version(main.id).draftId).toBeNull();
  expect(marks(main.id)).toEqual(['Rent!B1']);
});
