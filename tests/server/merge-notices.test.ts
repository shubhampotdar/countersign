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
    await wf.review(cr.id, 'approved', '', 'vp');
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
