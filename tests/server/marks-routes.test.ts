/**
 * Where a stored file's "not recalculated" marks come from is decided by the
 * file, not by the request: it inherits from the version the route names and
 * from the version its verified stamp names, each filtered against its own
 * source. So a marked version's downloaded copy, never opened in Excel,
 * arrives marked by every route that stores a file; the same copy saved by
 * Excel (no longer asking to be recalculated) arrives clear.
 */
import JSZip from 'jszip';
import { afterAll, beforeAll, describe, expect, it } from 'vitest';
import { makeXlsx } from '../helpers';
import { addPeople, openTestServices, type TestServices, PATIENT_TEST_MS } from './harness';

let s: TestServices;
let wsId = 0;
let otherWsId = 0;
let fileId = 0;
let v1 = 0;
let sourceDraft = 0;
let named = 0;
const MARKS = ['Rent!B1', 'Rent!C1'];

const marks = (versionId: number): string[] =>
  JSON.parse(s.wf.version(versionId).notRecalculated ?? '[]') as string[];

beforeAll(async () => {
  s = openTestServices();
  addPeople(s, [['ana', 'Ana', 'Analyst']]);
  wsId = s.wf.createWorkspace('Deals', '', { members: { ana: 'owner' } }).id;
  otherWsId = s.wf.createWorkspace('Elsewhere', '', { members: { ana: 'owner' } }).id;
  const book = await makeXlsx({ Rent: [[5, '=INDIRECT("A1")*2', '=INDIRECT("A1")*3']] });
  fileId = (await s.wf.addFile(wsId, 'Rent.xlsx', book, 'ana')).id;
  const draft = s.wf.startDraft(fileId, 'd', 'ana');
  sourceDraft = draft.id;
  v1 = (
    await s.wf.editDraft(
      draft.id,
      [{ kind: 'set', sheet: 'Rent', addr: 'A1', input: '6' }],
      'v1',
      'ana',
    )
  ).id;
  expect(marks(v1)).toEqual(MARKS);
}, PATIENT_TEST_MS);
afterAll(() => s.close());

/** v1's download; saved by Excel, it no longer asks to be recalculated (and keeps its stamp). */
async function copy(savedByExcel: boolean): Promise<Buffer> {
  const bytes = await s.wf.stampedDownload(v1, 'ana');
  if (!savedByExcel) return bytes;
  const zip = await JSZip.loadAsync(bytes);
  const workbook = (await zip.file('xl/workbook.xml')?.async('string')) ?? '';
  const saved = workbook.replace(/\s*fullCalcOnLoad="(1|true)"/, '');
  expect(saved).not.toBe(workbook);
  zip.file('xl/workbook.xml', saved);
  return zip.generateAsync({ type: 'nodebuffer' });
}

/** Place the copy, then open it as a draft at `versionId` as the web asks for it. */
async function placed(bytes: Buffer, which: 'matched' | 'draft base'): Promise<number> {
  const place = await s.wf.placeCopy(fileId, bytes, 'Rent.xlsx', 'ana');
  const versionId =
    which === 'draft base' && place.draft ? place.draft.baseVersionId : place.version.id;
  const opened = await s.wf.draftFromCopy(
    fileId,
    place.token ?? '',
    versionId,
    '',
    'back',
    'Rent.xlsx',
    'ana',
  );
  return opened.version.id;
}

let n = 0;
/** Each route stores `bytes` and gives the version it made. */
const ROUTES: Array<[string, (bytes: Buffer) => Promise<number>]> = [
  [
    'uploaded to its own draft',
    async (bytes) =>
      (await s.wf.addDraftVersion(sourceDraft, bytes, 'up', 'ana', 'upload', 'Rent.xlsx')).id,
  ],
  [
    'uploaded to another draft of the file, with changes of its own',
    async (bytes) => {
      const d = s.wf.startDraft(fileId, `other ${++n}`, 'ana');
      await s.wf.editDraft(
        d.id,
        [{ kind: 'set', sheet: 'Rent', addr: 'D1', input: '1' }],
        'e',
        'ana',
      );
      return (await s.wf.addDraftVersion(d.id, bytes, 'up', 'ana', 'upload', 'Rent.xlsx')).id;
    },
  ],
  [
    'uploaded to a new draft started from Main',
    async (bytes) => {
      const d = s.wf.startDraft(fileId, `fresh ${++n}`, 'ana');
      return (await s.wf.addDraftVersion(d.id, bytes, 'up', 'ana', 'upload', 'Rent.xlsx')).id;
    },
  ],
  ['placed, opened where it matched', (bytes) => placed(bytes, 'matched')],
  [
    'placed, opened as their own draft (at the draft’s base)',
    (bytes) => placed(bytes, 'draft base'),
  ],
  [
    'added as a new file in the same workspace',
    async (bytes) =>
      s.wf.addFile(wsId, `Copy ${++n}.xlsx`, bytes, 'ana').then((f) => f.mainVersionId),
  ],
  [
    'added as a new file in another workspace',
    async (bytes) =>
      s.wf.addFile(otherWsId, `Copy ${++n}.xlsx`, bytes, 'ana').then((f) => f.mainVersionId),
  ],
  [
    'returned after its draft was closed (a new draft from its base)',
    async (bytes) => {
      if (s.wf.draft(sourceDraft).status === 'active') s.wf.closeDraft(sourceDraft, 'ana');
      return placed(bytes, 'matched');
    },
  ],
];

describe.each(ROUTES)('a marked version’s copy %s', (_route, store) => {
  it('arrives marked when nobody recalculated it', async () => {
    named = await store(await copy(false));
    expect(marks(named)).toEqual(MARKS);
  });
  it('arrives clear when Excel saved it', async () => {
    named = await store(await copy(true));
    expect(marks(named)).toEqual([]);
  });
});
