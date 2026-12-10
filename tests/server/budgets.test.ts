/**
 * The engine's formula budget (D14), reached for real: a small file whose
 * one formula covers more than a million cells. Past the budget, links
 * through formulas are not followed, and the pages say so in a sentence
 * instead of showing nothing.
 */
import { afterAll, beforeAll, expect, it } from 'vitest';
import { FORMULA_WORK_BUDGET, TRACE_SKIPPED } from '../../src/engine/xlsx/formula';
import ExcelJS from 'exceljs';
import { addPeople, openTestServices, type TestServices } from './harness';

/** The sheet is 1,001 by 1,001 cells; its total covers all of them. */
const SIDE = 1001;

/**
 * A workbook with the total in A1, with its value as Excel would have saved
 * it, `rent` in A2, `other` in B2, and a cell far down and right.
 */
async function book(rent: number, other: number): Promise<Buffer> {
  const wb = new ExcelJS.Workbook();
  const ws = wb.addWorksheet('S');
  ws.getCell(1, 1).value = { formula: 'SUM(A2:ALM1001)', result: rent + other + 1 };
  ws.getCell(2, 1).value = rent;
  ws.getCell(2, 2).value = other;
  ws.getCell(SIDE, SIDE).value = 1;
  return Buffer.from(await wb.xlsx.writeBuffer());
}

let services: TestServices;
let fileId = 0;

beforeAll(async () => {
  expect(SIDE * SIDE).toBeGreaterThan(FORMULA_WORK_BUDGET);
  services = openTestServices();
  const { wf } = services;
  addPeople(services, [['own', 'Olu', 'Owner']]);
  const ws = wf.createWorkspace('Deals', '', {
    owner: 'own',
    requiredApprovals: 0,
    requireChecks: false,
  });
  fileId = (await wf.addFile(ws.id, 'Big.xlsx', await book(1, 1), 'own')).id;
  await wf.addKeyOutput(fileId, { label: 'Total', sheet: 'S', r: 1, c: 1 }, 'own');
}, 60_000);

afterAll(() => services.close());

it('says why an output that changed has no drivers listed', async () => {
  const { wf } = services;
  const base = wf.version(wf.file(fileId).mainVersionId);
  const draft = wf.startDraft(fileId, 'Rent', 'own');
  const head = await wf.addDraftVersion(
    draft.id,
    await book(5, 1),
    'Rent',
    'own',
    'upload',
    'Big.xlsx',
  );
  const rows = await wf.outputImpact(fileId, { blob: base.blob }, { blob: head.blob });
  expect(rows).toEqual([
    expect.objectContaining({ label: 'Total', changed: true, driversNotice: TRACE_SKIPPED }),
  ]);
  expect(rows[0].drivers).toBeUndefined();
}, 60_000);

it('says why a merge lists no interactions between the two sides', async () => {
  const { wf } = services;
  const draft = wf.startDraft(fileId, 'Other', 'own');
  await wf.addDraftVersion(draft.id, await book(1, 7), 'Other', 'own', 'upload', 'Big.xlsx');
  const cr = await wf.openChangeRequest(draft.id, 'Other', '', [], 'own');
  // Main moves meanwhile, on another cell
  const rent = wf.startDraft(fileId, 'Rent first', 'own');
  await wf.addDraftVersion(rent.id, await book(3, 1), 'Rent', 'own', 'upload', 'Big.xlsx');
  const first = await wf.openChangeRequest(rent.id, 'Rent first', '', [], 'own');
  await wf.merge(first.id, {}, 'own');
  expect(await wf.interactions(cr.id)).toEqual({
    pairs: [],
    sharedOutputs: [],
    notice: TRACE_SKIPPED,
  });
}, 60_000);
