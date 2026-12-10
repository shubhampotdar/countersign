/**
 * What a merge says about how it was written. The writer's notices already
 * include the plan's (a budget that made the merge coarser), so the merge
 * records the writer's alone, and each notice once.
 */
import { afterEach, expect, it } from 'vitest';
import { applyEdits } from '../../src/engine/xlsx/write';
import type { EngineWork } from '../../src/server/work/engine-work';
import { Workflow } from '../../src/server/workflow';
import { makeXlsx } from '../helpers';
import { addPeople, openTestServices, type TestServices } from './harness';

let services: TestServices;
afterEach(() => services.close());

const PLAN_NOTICE = 'A work budget made this merge coarser than usual.';
const WRITER_NOTICE = 'The merged file was rebuilt rather than patched.';

/** The engine, with notices added: the plan's, and the writer's on top of the plan's. */
function withNotices(engine: EngineWork): EngineWork {
  return {
    ready: () => engine.ready(),
    close: () => engine.close(),
    destroy: () => engine.destroy(),
    run: (async (name: string, args: unknown) => {
      const value = (await engine.run(name as never, args as never)) as Record<string, unknown>;
      if (name === 'merge') return { ...value, notices: [PLAN_NOTICE] };
      if (name === 'writeMerge') return { ...value, notices: [PLAN_NOTICE, WRITER_NOTICE] };
      return value;
    }) as EngineWork['run'],
  };
}

it('records each notice of a merge once', async () => {
  services = openTestServices();
  const { db, blobs, log } = services;
  const wf = new Workflow(db, blobs, log, withNotices(services.engine));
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
  /** A draft from Main as it is now, with one edit, approved. */
  async function approved(title: string, addr: string, input: string) {
    const draft = wf.startDraft(file.id, title, 'ana');
    const head = await blobs.get(wf.version(draft.headVersionId).blob);
    const edited = await applyEdits(head, [{ kind: 'set', sheet: 'Sheet1', addr, input }]);
    await wf.addDraftVersion(draft.id, edited, title, 'ana', 'upload', 'Model.xlsx');
    const cr = await wf.openChangeRequest(draft.id, title, '', ['vp'], 'ana');
    await wf.review(cr.id, 'approved', '', 'vp', wf.draft(wf.cr(cr.id).draftId).headVersionId);
    return cr;
  }
  const first = await approved('Rent', 'B1', '110');
  const second = await approved('Vacancy', 'B2', '0.07');
  await wf.merge(first.id, {}, 'vp');
  // Main has moved since the second draft started, so it is merged, not copied
  await wf.merge(second.id, {}, 'vp');
  const verified = db.events.ofChangeRequest(second.id).find((e) => e.type === 'cr.merge_verified');
  expect(JSON.parse(verified?.data ?? '{}').notices).toEqual([PLAN_NOTICE, WRITER_NOTICE]);
});

it('refuses a merge whose written file fails its self-check, saying so in its reason', async () => {
  services = openTestServices();
  const { db, blobs, log, engine } = services;
  // the engine, with a self-check that finds a cell missing from the written file
  const failing: EngineWork = {
    ready: () => engine.ready(),
    close: () => engine.close(),
    destroy: () => engine.destroy(),
    run: (async (name: string, args: unknown) => {
      const value = (await engine.run(name as never, args as never)) as Record<string, unknown>;
      if (name !== 'writeMerge') return value;
      return { ...value, blob: null, check: { ok: false, residue: ['Sheet1!B1 is missing'] } };
    }) as EngineWork['run'],
  };
  const wf = new Workflow(db, blobs, log, failing);
  addPeople(services, [
    ['ana', 'Ana', 'Analyst'],
    ['vp', 'Vera', 'VP'],
  ]);
  const ws = wf.createWorkspace('Test', '', { members: { ana: 'owner', vp: 'owner' } });
  const file = await wf.addFile(
    ws.id,
    'Model.xlsx',
    await makeXlsx({
      Sheet1: [
        ['Rent', 100],
        ['Vacancy', 0.05],
      ],
    }),
    'ana',
  );
  const crs = [];
  for (const [addr, input] of [
    ['B1', '110'],
    ['B2', '0.07'],
  ]) {
    const draft = wf.startDraft(file.id, addr, 'ana');
    await wf.editDraft(draft.id, [{ kind: 'set', sheet: 'Sheet1', addr, input }], addr, 'ana');
    const cr = await wf.openChangeRequest(draft.id, addr, '', ['vp'], 'ana');
    await wf.review(cr.id, 'approved', '', 'vp', wf.draft(wf.cr(cr.id).draftId).headVersionId);
    crs.push(cr);
  }
  await wf.merge(crs[0].id, {}, 'vp');
  // Main moved, so the second is written by merging, and its check fails
  await expect(wf.merge(crs[1].id, {}, 'vp')).rejects.toMatchObject({
    status: 409,
    extra: { reason: 'self_check_failed', residue: ['Sheet1!B1 is missing'] },
  });
});
