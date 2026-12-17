/**
 * Following formulas from one cell of a comparison of two versions, on the server: for a
 * recalculated cell, the edits that moved it; for an edited cell, the key outputs it feeds. The
 * page asks for the cell selected, and needs neither workbook whole for it.
 */
import { afterAll, beforeAll, describe, expect, it } from 'vitest';
import { ENTRIES_SHOWN } from '../../src/shared/api/bounds';
import { makeXlsx } from '../helpers';
import {
  ApiClient,
  openTestServices,
  startTestServer,
  type TestServer,
  type TestServices,
  PATIENT_TEST_MS,
} from './harness';

let s: TestServices;
let server: TestServer;
let ana: ApiClient;
let out: ApiClient;
let ws = 0;
let before = 0;
let after = 0;

const PASSWORD = 'a long password';
/** rows of inputs, each feeding the total in A1; every other one is edited in the later version */
const INPUTS = 2 * (ENTRIES_SHOWN + 30);
const EDITED = INPUTS / 2;

async function account(id: string): Promise<ApiClient> {
  s.db.users.insertAccount({
    id,
    name: id,
    title: '',
    team: '',
    initials: id[0].toUpperCase(),
    color: '#000',
    email: `${id}@example.com`,
    role: 'member',
    passwordHash: await s.identity.passwords.hash(PASSWORD),
  });
  const client = new ApiClient(server);
  await client.call('POST', '/auth/sign-in', {
    json: { email: `${id}@example.com`, password: PASSWORD },
  });
  return client;
}

beforeAll(async () => {
  s = openTestServices();
  server = await startTestServer(s);
  ana = await account('ana');
  out = await account('out');
  ws = s.wf.createWorkspace('W', '', { members: { ana: 'owner' } }).id;
  s.wf.createWorkspace('Other', '', { members: { out: 'owner' } });
  // S: A1 totals column B (rows 2 on, each its own input), C1 doubles A1, D1 stands alone
  const rows: (string | number)[][] = [[`=SUM(B2:B${INPUTS + 1})`, 0, '=A1*2', 7]];
  for (let r = 0; r < INPUTS; r++) rows.push(['', r]);
  const file = await s.wf.addFile(ws, 'Model.xlsx', await makeXlsx({ S: rows }), 'ana');
  await s.wf.addKeyOutput(file.id, { sheet: 'S', r: 1, c: 3, label: 'Doubled total' }, 'ana');
  before = file.mainVersionId;
  const draft = s.wf.startDraft(file.id, 'd', 'ana');
  // every other input edited, so each is an edit of its own
  const edits = Array.from({ length: EDITED }, (_, k) => ({
    kind: 'set' as const,
    sheet: 'S',
    addr: `B${2 * k + 2}`,
    input: String(1000 + k),
  }));
  await s.wf.editDraft(draft.id, edits, 'e', 'ana');
  after = s.wf.draft(draft.id).headVersionId;
}, PATIENT_TEST_MS);

afterAll(async () => {
  await server.close();
  await s.close();
}, PATIENT_TEST_MS);

interface DriverRef {
  kind: string;
  sheet: string;
  range: string;
  count: number;
}
interface Traced {
  trace: {
    movedBy?: DriverRef[];
    movedByCount?: number;
    feeds?: string[];
    notice?: string;
  } | null;
}

const trace = (query: string, as = ana, a = before, b = after) =>
  as.call('GET', `/versions/${a}/trace/${b}?${query}`);

describe('following formulas from a cell', () => {
  it('names the edits that moved a recalculated cell, a page of them with how many', async () => {
    const reply = await trace('side=new&sheet=S&r=1&c=1');
    expect(reply.status, JSON.stringify(reply.json).slice(0, 300)).toBe(200);
    const { trace: found } = reply.json as Traced;
    expect(found?.movedBy?.length).toBe(Math.min(EDITED, ENTRIES_SHOWN));
    expect(found?.movedByCount).toBe(EDITED);
    expect(found?.movedBy?.[0]).toMatchObject({ kind: 'input', sheet: 'S', range: 'B2' });
    // and through another formula
    const doubled = (await trace('side=new&sheet=S&r=1&c=3')).json as Traced;
    expect(doubled.trace?.movedByCount).toBe(EDITED);
  });

  it('names the key outputs an edited cell feeds', async () => {
    const { trace: found } = (await trace('side=new&sheet=S&r=2&c=2')).json as Traced;
    expect(found).toEqual({ feeds: ['Doubled total'] });
  });

  it('has nothing to say of a cell that did not change and feeds nothing', async () => {
    expect(((await trace('side=new&sheet=S&r=1&c=4')).json as Traced).trace).toBeNull();
    expect(((await trace('side=old&sheet=S&r=1&c=4')).json as Traced).trace).toBeNull();
  });

  it('refuses a sheet not compared, a cell off the sheet, and versions of two files', async () => {
    expect((await trace('side=new&sheet=Nope&r=1&c=1')).status).toBe(404);
    expect((await trace('side=new&sheet=S&r=0&c=1')).status).toBe(400);
    expect((await trace('side=sideways&sheet=S&r=1&c=1')).status).toBe(400);
    const other = await s.wf.addFile(ws, 'Other.xlsx', await makeXlsx({ S: [[1]] }), 'ana');
    expect((await trace('side=new&sheet=S&r=1&c=1', ana, before, other.mainVersionId)).status).toBe(
      400,
    );
  });

  it('is shown to members only', async () => {
    expect((await trace('side=new&sheet=S&r=1&c=1', out)).status).toBe(404);
  });
});
