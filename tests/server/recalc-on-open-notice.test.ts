/**
 * A workbook can ask Excel to recalculate it when it is opened, which says its
 * stored values may be out of date. When the engine wrote the file, its marks
 * already say which formulas were not recalculated, so nothing more is said.
 * When nothing the engine wrote is in its line, no marks say which cells, so
 * its version carries the notice instead, where notices already show.
 */
import JSZip from 'jszip';
import { afterEach, beforeEach, expect, it } from 'vitest';
import { RECALC_ON_OPEN_NOTICE } from '../../src/engine';
import { makeXlsx } from '../helpers';
import { addPeople, openTestServices, type TestServices } from './harness';

let s: TestServices;
beforeEach(() => {
  s = openTestServices();
  addPeople(s, [['ana', 'Ana', 'Analyst']]);
});
afterEach(() => s.close());

/** A workbook from elsewhere that asks to be recalculated on opening. */
async function asking(rows: number[][]): Promise<Buffer> {
  const zip = await JSZip.loadAsync(await makeXlsx({ Rent: rows }));
  const workbook = (await zip.file('xl/workbook.xml')?.async('string')) ?? '';
  // ExcelJS writes a calcPr of its own: it gains the flag
  const flagged = workbook.replace(/<calcPr\b[^>]*?\/?>/, '<calcPr fullCalcOnLoad="1"/>');
  expect(flagged).not.toBe(workbook);
  zip.file('xl/workbook.xml', flagged);
  return zip.generateAsync({ type: 'nodebuffer' });
}

const noticesOf = (versionId: number): string[] =>
  JSON.parse(s.wf.version(versionId).notices ?? '[]') as string[];

it('says it of a file from elsewhere that asks, as a new file and as a draft version', async () => {
  const ws = s.wf.createWorkspace('W', '', { members: { ana: 'owner' } });
  const file = await s.wf.addFile(ws.id, 'Book.xlsx', await asking([[1, 2]]), 'ana');
  expect(file.notices).toContain(RECALC_ON_OPEN_NOTICE);
  expect(noticesOf(s.wf.file(file.id).mainVersionId)).toContain(RECALC_ON_OPEN_NOTICE);

  // a file that does not ask, then one from elsewhere that does, uploaded to a draft of it
  const plain = await s.wf.addFile(ws.id, 'Plain.xlsx', await makeXlsx({ Rent: [[1, 2]] }), 'ana');
  expect(plain.notices).not.toContain(RECALC_ON_OPEN_NOTICE);
  const draft = s.wf.startDraft(plain.id, 'd', 'ana');
  const v = await s.wf.addDraftVersion(
    draft.id,
    await asking([[1, 3]]),
    'up',
    'ana',
    'upload',
    'Plain.xlsx',
  );
  expect(noticesOf(v.id)).toContain(RECALC_ON_OPEN_NOTICE);
  // its untouched copy, returned: still nothing the engine wrote in its line
  const again = await s.wf.addDraftVersion(
    draft.id,
    await asking([[1, 4]]),
    'up',
    'ana',
    'upload',
    'Plain.xlsx',
  );
  expect(noticesOf(again.id)).toContain(RECALC_ON_OPEN_NOTICE);
});

it('does not say it of a file the engine wrote, or of a copy of one returned untouched', async () => {
  const ws = s.wf.createWorkspace('W', '', { members: { ana: 'owner' } });
  const file = await s.wf.addFile(ws.id, 'Book.xlsx', await makeXlsx({ Rent: [[1, 2]] }), 'ana');
  const draft = s.wf.startDraft(file.id, 'd', 'ana');
  const written = await s.wf.editDraft(
    draft.id,
    [{ kind: 'set', sheet: 'Rent', addr: 'A1', input: '5' }],
    'e',
    'ana',
  );
  // the engine's write asks to be recalculated, and says so itself through its marks
  const zip = await JSZip.loadAsync(await s.wf.stampedDownload(written.id, 'ana'));
  expect(await zip.file('xl/workbook.xml')?.async('string')).toMatch(/fullCalcOnLoad="1"/);
  expect(noticesOf(written.id)).not.toContain(RECALC_ON_OPEN_NOTICE);
  // downloaded and returned untouched, twice: it descends from the engine's write
  for (let generation = 1; generation <= 2; generation++) {
    const latest = s.wf.draft(draft.id).headVersionId;
    // the download carries its version stamp, so its bytes are not the stored version's
    const back = await s.wf.addDraftVersion(
      draft.id,
      await s.wf.stampedDownload(latest, 'ana'),
      'back',
      'ana',
      'upload',
      'Book.xlsx',
    );
    expect(noticesOf(back.id)).not.toContain(RECALC_ON_OPEN_NOTICE);
  }
});
