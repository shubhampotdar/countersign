/**
 * A version the app wrote without recalculating some formulas keeps that list,
 * and every reading of it knows: the change request's diff names the cells,
 * the checks that read values did not run, and the version page marks them.
 * A version with the same bytes but no list is not marked.
 */
import { afterAll, beforeAll, describe, expect, it, vi } from 'vitest';
import type { CheckRun } from '../../src/shared/api/change-requests';
import { makeXlsx } from '../helpers';
import {
  ApiClient,
  openTestServices,
  startTestServer,
  type TestServer,
  type TestServices,
  PATIENT,
  PATIENT_TEST_MS,
} from './harness';

let services: TestServices;
let server: TestServer;
let ana: ApiClient;
let workspaceId = 0;

async function ok<T>(method: string, url: string, json?: unknown): Promise<T> {
  const reply = await ana.call(method, url, { json });
  expect(reply.status, `${method} ${url}: ${JSON.stringify(reply.json)}`).toBe(200);
  return reply.json as T;
}

type Cells = Record<string, { stale?: boolean }>;
const staleIn = (view: { model: { sheets: Array<{ name: string; cells: Cells }> } }) =>
  view.model.sheets.flatMap((sheet) =>
    Object.entries(sheet.cells)
      .filter(([, cell]) => cell.stale)
      .map(([key]) => `${sheet.name}:${key}`),
  );

beforeAll(async () => {
  services = openTestServices();
  server = await startTestServer(services);
  services.db.users.insertAccount({
    id: 'ana',
    name: 'Ana Owner',
    title: '',
    team: '',
    initials: 'A',
    color: '#000',
    email: 'ana@example.com',
    role: 'member',
    passwordHash: await services.identity.passwords.hash('a long password'),
  });
  ana = new ApiClient(server);
  await ok('POST', '/auth/sign-in', { email: 'ana@example.com', password: 'a long password' });
  workspaceId = services.wf.createWorkspace('Deals', '', { members: { ana: 'owner' } }).id;
}, PATIENT_TEST_MS);

afterAll(async () => {
  await server.close();
  services.close();
}, PATIENT_TEST_MS);

describe('cells the app could not recalculate', () => {
  it('are known to the diff, the checks and the version page, and only for that version', async () => {
    const book = await makeXlsx({ S: [[5, '=INDIRECT("A1")*2']] });
    const file = await services.wf.addFile(workspaceId, 'Book.xlsx', book, 'ana');
    const draft = await ok<{ id: number; headVersionId: number }>(
      'POST',
      `/files/${file.id}/drafts`,
      { name: 'Rent' },
    );
    const written = await ok<{ id: number }>('POST', `/drafts/${draft.id}/edits`, {
      edits: [{ kind: 'set', sheet: 'S', addr: 'A1', input: '6' }],
      headVersionId: draft.headVersionId,
    });
    const cr = await ok<{ id: number }>('POST', `/drafts/${draft.id}/change-request`, {
      title: 'Rent up',
    });

    const diff = await ok<{ diff: { notRecalculated?: string[] } }>(
      'GET',
      `/change-requests/${cr.id}/diff`,
    );
    expect(diff.diff.notRecalculated).toEqual(['S!B1']);

    await vi.waitFor(async () => {
      const page = await ok<{ checks: CheckRun[] }>('GET', `/change-requests/${cr.id}`);
      const builtIn = page.checks.filter((c) => c.source === 'built-in');
      expect(builtIn.length).toBeGreaterThan(0);
      expect(builtIn.some((c) => c.status === 'not-run' && /S!B1/.test(c.summary))).toBe(true);
    }, PATIENT);

    expect(staleIn(await ok('GET', `/versions/${written.id}/view`))).toEqual(['S:1:2']);

    // the same bytes, stored as another file's first version, have no list and no marks
    const bytes = await services.blobs.get(services.wf.version(written.id).blob);
    const copy = await services.wf.addFile(workspaceId, 'Copy.xlsx', bytes, 'ana');
    expect(services.wf.version(copy.mainVersionId).blob).toBe(services.wf.version(written.id).blob);
    expect(staleIn(await ok('GET', `/versions/${copy.mainVersionId}/view`))).toEqual([]);
  });

  it('say why the checks could not run and how to fix it, and a copy saved by Excel lifts the block', async () => {
    const book = await makeXlsx({ Rent: [[5, '=INDIRECT("A1")*2']] });
    const file = await services.wf.addFile(workspaceId, 'Rent.xlsx', book, 'ana');
    const draft = await ok<{ id: number; headVersionId: number }>(
      'POST',
      `/files/${file.id}/drafts`,
      {
        name: 'Rent',
      },
    );
    const written = await ok<{ id: number }>('POST', `/drafts/${draft.id}/edits`, {
      edits: [{ kind: 'set', sheet: 'Rent', addr: 'A1', input: '6' }],
      headVersionId: draft.headVersionId,
    });
    const cr = await ok<{ id: number }>('POST', `/drafts/${draft.id}/change-request`, {
      title: 'Rent up',
    });
    const page = () =>
      ok<{ checks: CheckRun[]; blockers: string[] }>('GET', `/change-requests/${cr.id}`);
    const ADVICE = 'Open the draft in Excel, save it, and upload it as a new version.';

    await vi.waitFor(async () => {
      const notRun = (await page()).checks.filter((c) => c.status === 'not-run');
      expect(notRun.map((c) => c.name)).toEqual([
        'No new formula errors',
        'Balance checks equal zero',
      ]);
      for (const check of notRun)
        expect(check.summary).toBe(
          `This check could not run because 1 formula was not recalculated (Rent!B1). ${ADVICE}`,
        );
      // the cells, each with its sheet and address, so a page need not read them out of the sentence
      for (const check of notRun)
        expect(check.details).toEqual([
          {
            location: 'Rent!B1',
            sheet: 'Rent',
            addr: 'B1',
            message:
              'This formula was not recalculated: it shows the value it had before the change.',
          },
        ]);
    }, PATIENT);
    const blocked = (await page()).blockers;
    expect(blocked).toContain(
      `2 checks could not run because 1 formula was not recalculated (Rent!B1). ${ADVICE}`,
    );
    expect(blocked.join(' ')).not.toMatch(/did not run/);

    // the same workbook as Excel saves it: its values are Excel's, so nothing is stale
    const saved = await makeXlsx({ Rent: [[6, '=INDIRECT("A1")*2']] });
    const form = new FormData();
    form.append('file', new Blob([new Uint8Array(saved)]), 'Rent.xlsx');
    form.append('message', 'Saved in Excel');
    form.append('headVersionId', String(written.id));
    const upload = await ana.call('POST', `/drafts/${draft.id}/versions`, { form });
    expect(upload.status, JSON.stringify(upload.json)).toBe(200);

    await vi.waitFor(async () => {
      const now = await page();
      const builtIn = now.checks.filter((c) => c.source === 'built-in');
      expect(builtIn.length).toBeGreaterThan(0);
      // every check ran: passed, or found nothing to check
      expect(builtIn.filter((c) => !['passed', 'neutral'].includes(c.status))).toEqual([]);
      expect(now.blockers.join(' ')).not.toMatch(/could not run/);
    }, PATIENT);
  });
});
