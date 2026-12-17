/**
 * A window of a sheet and a cell's trace are read like every other engine read: the same one
 * asked again is answered from what was kept, one being worked out is shared, a failure is
 * remembered rather than worked out again, and each person may ask for so many in a while.
 */
import { afterAll, beforeAll, expect, it, vi } from 'vitest';
import { SHEET_WINDOWS_PER_PERSON, TRACES_PER_PERSON } from '../../src/shared/api/versions';
import { makeXlsx } from '../helpers';
import {
  ApiClient,
  openTestServices,
  PATIENT_TEST_MS,
  startTestServer,
  type TestServer,
  type TestServices,
} from './harness';

let s: TestServices;
let server: TestServer;
let ana: ApiClient;
let ids: { a: number; b: number; c: number };

beforeAll(async () => {
  s = openTestServices();
  server = await startTestServer(s);
  s.db.users.insertAccount({
    id: 'ana',
    name: 'Ana',
    title: '',
    team: '',
    initials: 'A',
    color: '#000',
    email: 'ana@example.com',
    role: 'member',
    passwordHash: await s.identity.passwords.hash('a long password'),
  });
  ana = new ApiClient(server);
  await ana.call('POST', '/auth/sign-in', {
    json: { email: 'ana@example.com', password: 'a long password' },
  });
  const ws = s.wf.createWorkspace('W', '', { members: { ana: 'owner' } }).id;
  const file = await s.wf.addFile(ws, 'Book.xlsx', await makeXlsx({ S: [[1, '=A1*2']] }), 'ana');
  await s.wf.addKeyOutput(file.id, { sheet: 'S', r: 0, c: 1, label: 'Total' }, 'ana');
  const draft = s.wf.startDraft(file.id, 'd', 'ana');
  await s.wf.editDraft(draft.id, [{ kind: 'set', sheet: 'S', addr: 'A1', input: '5' }], 'v', 'ana');
  const b = s.wf.draft(draft.id).headVersionId;
  await s.wf.editDraft(draft.id, [{ kind: 'set', sheet: 'S', addr: 'A1', input: '6' }], 'w', 'ana');
  ids = { a: file.mainVersionId, b, c: s.wf.draft(draft.id).headVersionId };
}, PATIENT_TEST_MS);

afterAll(async () => {
  await server.close();
  s.close();
}, PATIENT_TEST_MS);

const window = (rows: number) =>
  ana.call('GET', `/versions/${ids.b}/sheet-window?sheet=S&rows=${rows}&cols=5`);
const trace = (c: number) =>
  ana.call('GET', `/versions/${ids.a}/trace/${ids.b}?side=new&sheet=S&r=1&c=${c}`);
const runsOf = (spy: { mock: { calls: unknown[][] } }, task: string) =>
  spy.mock.calls.filter(([name]) => name === task).length;

it('answers the same window and the same trace again without working them out again', async () => {
  const spy = vi.spyOn(s.engine, 'run');
  try {
    for (let i = 0; i < 3; i++) {
      expect((await window(7)).status).toBe(200);
      expect((await trace(1)).status).toBe(200);
    }
    expect(runsOf(spy, 'sheetWindow')).toBe(1);
    expect(runsOf(spy, 'traceCell')).toBe(1);
    // another window is another read
    expect((await window(8)).status).toBe(200);
    expect(runsOf(spy, 'sheetWindow')).toBe(2);
  } finally {
    spy.mockRestore();
  }
});

it('remembers a window it could not work out, rather than trying again at once', async () => {
  const run = s.engine.run.bind(s.engine);
  const spy = vi
    .spyOn(s.engine, 'run')
    .mockImplementation(((name, args) =>
      name === 'sheetWindow'
        ? Promise.reject(new Error('the worker stopped'))
        : run(name, args)) as typeof s.engine.run);
  try {
    expect((await window(9)).status).toBeGreaterThanOrEqual(500);
    expect((await window(9)).status).toBeGreaterThanOrEqual(500);
    expect(runsOf(spy, 'sheetWindow')).toBe(1);
  } finally {
    spy.mockRestore();
  }
});

it('says when it could not work out which key outputs a cell feeds, never that there is nothing', async () => {
  const run = s.engine.run.bind(s.engine);
  const spy = vi
    .spyOn(s.engine, 'run')
    .mockImplementation(((name, args) =>
      name === 'outputPositions'
        ? Promise.reject(new Error('the worker stopped'))
        : run(name, args)) as typeof s.engine.run);
  try {
    // an empty cell: nothing to follow, but that is not known of the key outputs
    const reply = await ana.call(
      'GET',
      `/versions/${ids.b}/trace/${ids.c}?side=new&sheet=S&r=1&c=5`,
    );
    expect(reply.status, JSON.stringify(reply.json)).toBe(200);
    expect(reply.json).toMatchObject({
      trace: { notice: expect.stringContaining('could not be worked out') },
    });
  } finally {
    spy.mockRestore();
  }
});

it('lets one person ask for so many windows and traces in a while', async () => {
  const person = 'user:ana';
  expect(SHEET_WINDOWS_PER_PERSON.max).toBeGreaterThanOrEqual(300);
  expect(() => {
    for (;;) s.identity.limits.sheetWindows.take(person);
  }).toThrow('Too many parts of sheets');
  const refused = await window(7);
  expect(refused.status).toBe(429);
  expect(refused.headers.get('retry-after')).toMatch(/^\d+$/);
  expect(TRACES_PER_PERSON.max).toBeGreaterThan(0);
  expect(() => {
    for (;;) s.identity.limits.traces.take(person);
  }).toThrow('Too many traces');
  expect((await trace(1)).status).toBe(429);
});
