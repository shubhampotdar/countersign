/**
 * Two merges into one file at the same moment: each was computed against the
 * Main it saw, so only the first may write. The second is refused with 409,
 * and Main's history keeps every merge's parents right.
 */
import { afterEach, expect, it } from 'vitest';
import { applyEdits } from '../../src/engine/xlsx/write';
import { makeXlsx } from '../helpers';
import { addPeople, openTestServices, type TestServices } from './harness';

let services: TestServices;
afterEach(() => services.close());

it('lets one of two simultaneous merges into a file through, and refuses the other with 409', async () => {
  services = openTestServices();
  const { wf, blobs, db } = services;
  addPeople(services, [
    ['ana', 'Ana', 'Analyst'],
    ['vp', 'Vera', 'VP'],
  ]);
  const ws = wf.createWorkspace('Test', '', { members: { ana: 'owner', vp: 'owner' } });
  const book = await makeXlsx({
    Sheet1: [
      ['Rent', 100],
      ['Vacancy', 0.05],
    ],
  });
  const file = await wf.addFile(ws.id, 'Model.xlsx', book, 'ana');
  const first = wf.version(file.mainVersionId);
  async function approved(title: string, addr: string, input: string) {
    const draft = wf.startDraft(file.id, title, 'ana');
    const head = await blobs.get(wf.version(draft.headVersionId).blob);
    const edited = await applyEdits(head, [{ kind: 'set', sheet: 'Sheet1', addr, input }]);
    await wf.addDraftVersion(draft.id, edited, title, 'ana', 'upload', 'Model.xlsx');
    const cr = await wf.openChangeRequest(draft.id, title, '', ['vp'], 'ana');
    await wf.review(cr.id, 'approved', '', 'vp', wf.draft(wf.cr(cr.id).draftId).headVersionId);
    return cr;
  }
  const rent = await approved('Rent', 'B1', '110');
  const vacancy = await approved('Vacancy', 'B2', '0.07');

  const outcomes = await Promise.allSettled([
    wf.merge(rent.id, {}, 'vp'),
    wf.merge(vacancy.id, {}, 'vp'),
  ]);
  const merged = outcomes.filter((o) => o.status === 'fulfilled');
  const refused = outcomes.filter((o) => o.status === 'rejected');
  expect(merged).toHaveLength(1);
  expect(refused).toHaveLength(1);
  expect(refused[0].reason).toMatchObject({
    code: 'conflict',
    status: 409,
    extra: { reason: 'main_moved' },
  });
  expect(String(refused[0].reason.message)).toMatch(/Main has changed/);

  // Main moved once, from the version both drafts started on
  const main = db.versions.mainOf(file.id);
  expect(main.map((v) => v.number)).toEqual([2, 1]);
  expect(main[0].parentId).toBe(first.id);
  expect(wf.file(file.id).mainVersionId).toBe(main[0].id);

  // the refused one merges cleanly now, on top of the first
  const loser = merged[0].value.changeRequestId === rent.id ? vacancy : rent;
  const second = await wf.merge(loser.id, {}, 'vp');
  expect(second.parentId).toBe(main[0].id);
  expect(second.number).toBe(3);
});
