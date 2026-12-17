/**
 * Two things at the same moment, where one reads, waits for the engine, and
 * then writes (race.ts). Whatever the second does in that wait, the first
 * must either see it or refuse; it must never write over it.
 */
import { afterEach, beforeEach, describe, expect, it } from 'vitest';
import { applyEdits } from '../../src/engine/xlsx/write';
import { makeXlsx } from '../helpers';
import {
  addPeople,
  ApiClient,
  openTestServices,
  startTestServer,
  type TestServer,
  type TestServices,
  PATIENT_TEST_MS,
} from './harness';
import { meanwhile } from './race';

let s: TestServices;
let fileId = 0;

beforeEach(async () => {
  s = openTestServices();
  addPeople(s, [
    ['ana', 'Ana', 'Analyst'],
    ['vp', 'Vera', 'VP'],
    ['own', 'Owen', 'Owner'],
  ]);
  const ws = s.wf.createWorkspace('Test', '', {
    members: { ana: 'editor', vp: 'reviewer', own: 'owner' },
  });
  const book = await makeXlsx({
    Sheet1: [
      ['Rent', 100],
      ['Vacancy', 0.05],
      ['Fees', 10],
    ],
  });
  fileId = (await s.wf.addFile(ws.id, 'Model.xlsx', book, 'own')).id;
}, PATIENT_TEST_MS);
afterEach(() => s.close());

const set = (addr: string, input: string) => [
  { kind: 'set' as const, sheet: 'Sheet1', addr, input },
];

/** A change request by Ana with one edit, approved by Vera; Main moved under it when `moved`. */
async function approved(moved: boolean) {
  const draft = s.wf.startDraft(fileId, 'Rent', 'ana');
  await s.wf.editDraft(draft.id, set('B1', '110'), 'rent', 'ana');
  const cr = await s.wf.openChangeRequest(draft.id, 'Rent', '', ['vp'], 'ana');
  if (moved) {
    // another merged change, so this merge has engine work to do
    const other = s.wf.startDraft(fileId, 'Fees', 'own');
    await s.wf.editDraft(other.id, set('B3', '12'), 'fees', 'own');
    const ocr = await s.wf.openChangeRequest(other.id, 'Fees', '', ['vp'], 'own');
    s.wf.review(ocr.id, 'approved', '', 'vp', s.wf.draft(s.wf.cr(ocr.id).draftId).headVersionId);
    await s.wf.merge(ocr.id, {}, 'own');
  }
  s.wf.review(cr.id, 'approved', '', 'vp', s.wf.draft(s.wf.cr(cr.id).draftId).headVersionId);
  return { cr, draft };
}

it('never merges a version added to the draft while the merge was being prepared', async () => {
  const { cr, draft } = await approved(true);
  const mainBefore = s.wf.file(fileId).mainVersionId;
  const {
    first: merge,
    second: edit,
    paused,
  } = await meanwhile(
    s.engine,
    () => s.wf.merge(cr.id, {}, 'ana'),
    () => s.wf.editDraft(draft.id, set('B2', '0.5'), 'not reviewed', 'ana'),
  );
  expect(paused).toBe(true);
  expect(edit.status).toBe('fulfilled');
  expect(merge.status).toBe('rejected');
  expect(merge.status === 'rejected' && merge.reason).toMatchObject({ status: 409 });
  expect(s.wf.file(fileId).mainVersionId).toBe(mainBefore);
  expect(s.wf.cr(cr.id).status).toBe('open');
});

it('keeps both of two edits saved to one draft at once, or refuses the second', async () => {
  const draft = s.wf.startDraft(fileId, 'Two', 'ana');
  const { first, second } = await meanwhile(
    s.engine,
    () => s.wf.editDraft(draft.id, set('B1', '111'), 'first', 'ana'),
    () => s.wf.editDraft(draft.id, set('B2', '0.06'), 'second', 'ana'),
  );
  expect(second.status).toBe('fulfilled');
  // the first started from the version before the second's: it is refused, not written over it
  expect(first.status).toBe('rejected');
  expect(first.status === 'rejected' && first.reason).toMatchObject({ status: 409 });
  const head = s.wf.version(s.wf.draft(draft.id).headVersionId);
  expect(head.message).toBe('second');
});

it('refuses an approval of a version that is no longer the newest', async () => {
  const draft = s.wf.startDraft(fileId, 'Rent', 'ana');
  const v1 = await s.wf.editDraft(draft.id, set('B1', '110'), 'v1', 'ana');
  const cr = await s.wf.openChangeRequest(draft.id, 'Rent', '', ['vp'], 'ana');
  await s.wf.editDraft(draft.id, set('B2', '0.5'), 'v2', 'ana');
  expect(() => s.wf.review(cr.id, 'approved', '', 'vp', v1.id)).toThrow(
    expect.objectContaining({ status: 409 }),
  );
  expect(s.db.reviews.ofChangeRequest(cr.id)).toEqual([]);
  const head = s.wf.draft(draft.id).headVersionId;
  s.wf.review(cr.id, 'approved', '', 'vp', head);
});

it('refuses a merge when the change request is closed while the merge is prepared', async () => {
  const { cr } = await approved(true);
  const mainBefore = s.wf.file(fileId).mainVersionId;
  const { first: merge, paused } = await meanwhile(
    s.engine,
    () => s.wf.merge(cr.id, {}, 'ana'),
    async () => s.wf.closeChangeRequest(cr.id, 'ana'),
  );
  expect(paused).toBe(true);
  expect(merge.status === 'rejected' && merge.reason).toMatchObject({ status: 409 });
  expect(s.wf.file(fileId).mainVersionId).toBe(mainBefore);
  expect(s.wf.cr(cr.id).status).toBe('closed');
});

it('refuses a merge when an approval is dismissed while the merge is prepared', async () => {
  const { cr } = await approved(true);
  const mainBefore = s.wf.file(fileId).mainVersionId;
  const { first: merge } = await meanwhile(
    s.engine,
    () => s.wf.merge(cr.id, {}, 'ana'),
    async () => s.db.reviews.dismissApprovals(cr.id, 'withdrawn'),
  );
  expect(merge.status === 'rejected' && merge.reason).toMatchObject({ status: 409 });
  expect(s.wf.file(fileId).mainVersionId).toBe(mainBefore);
});

it('merges nothing when a returned copy lands in the draft while the merge is prepared', async () => {
  const { cr, draft } = await approved(true);
  const back = await applyEdits(
    await makeXlsx({
      Sheet1: [
        ['Rent', 100],
        ['Vacancy', 0.05],
        ['Fees', 10],
      ],
    }),
    set('B2', '0.07'),
  );
  const placed = await s.wf.placeCopy(fileId, back, 'back.xlsx', 'ana');
  const head = s.wf.draft(draft.id).headVersionId;
  const mainBefore = s.wf.file(fileId).mainVersionId;
  const {
    first: merged,
    second: copied,
    paused,
  } = await meanwhile(
    s.engine,
    () => s.wf.merge(cr.id, {}, 'ana'),
    () => s.wf.draftFromCopy(fileId, placed.token, head, '', '', 'back.xlsx', 'ana'),
  );
  expect(paused).toBe(true);
  expect(copied.status).toBe('fulfilled');
  expect(merged.status === 'rejected' && merged.reason).toMatchObject({ status: 409 });
  expect(s.wf.file(fileId).mainVersionId).toBe(mainBefore);
  expect(s.wf.draft(draft.id).headVersionId).not.toBe(head);
});

describe('a person removed from the workspace while the engine works for them', () => {
  let server: TestServer;
  let client: ApiClient;
  let wsId = 0;
  let demoFile = 0;

  beforeEach(async () => {
    await s.close();
    s = openTestServices({ demo: true });
    addPeople(s, [
      ['ana', 'Ana', 'Analyst'],
      ['vp', 'Vera', 'VP'],
    ]);
    wsId = s.wf.createWorkspace('Test', '', { members: { ana: 'owner', vp: 'reviewer' } }).id;
    const book = await makeXlsx({
      Sheet1: [
        ['Rent', 100],
        ['Fees', 10],
      ],
    });
    demoFile = (await s.wf.addFile(wsId, 'Model.xlsx', book, 'ana')).id;
    server = await startTestServer(s);
    client = await new ApiClient(server).demoSignIn('ana');
  }, PATIENT_TEST_MS);
  afterEach(() => server.close());

  it('saves nothing for them', async () => {
    const draft = s.wf.startDraft(demoFile, 'Rent', 'ana');
    const head = s.wf.draft(draft.id).headVersionId;
    const { first: saved, paused } = await meanwhile(
      s.engine,
      () =>
        client.call('POST', `/drafts/${draft.id}/edits`, {
          json: { edits: set('B1', '120'), message: '', headVersionId: head },
        }),
      async () => s.db.members.remove(wsId, 'ana'),
    );
    expect(paused).toBe(true);
    expect(saved.status === 'fulfilled' && saved.value.status).toBe(404);
    expect(s.wf.draft(draft.id).headVersionId).toBe(head);
  });

  it('merges nothing for them', async () => {
    const draft = s.wf.startDraft(demoFile, 'Rent', 'ana');
    await s.wf.editDraft(draft.id, set('B1', '110'), 'rent', 'ana');
    const cr = await s.wf.openChangeRequest(draft.id, 'Rent', '', ['vp'], 'ana');
    const other = s.wf.startDraft(demoFile, 'Fees', 'ana');
    await s.wf.editDraft(other.id, set('B2', '12'), 'fees', 'ana');
    const ocr = await s.wf.openChangeRequest(other.id, 'Fees', '', ['vp'], 'ana');
    s.wf.review(ocr.id, 'approved', '', 'vp', s.wf.draft(s.wf.cr(ocr.id).draftId).headVersionId);
    await s.wf.merge(ocr.id, {}, 'ana');
    s.wf.review(cr.id, 'approved', '', 'vp', s.wf.draft(s.wf.cr(cr.id).draftId).headVersionId);
    const mainBefore = s.wf.file(demoFile).mainVersionId;
    const shown = {
      mainVersionId: s.wf.file(s.wf.cr(cr.id).fileId).mainVersionId,
      draftVersionId: s.wf.draft(s.wf.cr(cr.id).draftId).headVersionId,
    };
    const { first: merged } = await meanwhile(
      s.engine,
      () => client.call('POST', `/change-requests/${cr.id}/merge`, { json: shown }),
      async () => s.db.members.remove(wsId, 'ana'),
    );
    expect(merged.status === 'fulfilled' && merged.value.status).toBe(404);
    expect(s.wf.file(demoFile).mainVersionId).toBe(mainBefore);
  });
});
