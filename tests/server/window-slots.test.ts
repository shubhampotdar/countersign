/**
 * A comparison jumping to a far part of a sheet asks for several windows at once. Each person
 * may have only so many tasks in the workers (COUNTERSIGN_TASKS_PER_PERSON), but a window
 * already worked out is answered from what was kept: it takes no task and is never refused for
 * them. One that needs a task while the person's are all busy is refused with a Retry-After of
 * a second or two, the time a window takes, not a minute.
 */
import { afterAll, beforeAll, expect, it } from 'vitest';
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
let version = 0;

beforeAll(async () => {
  s = openTestServices({}, { workers: 1, tasksPerPerson: 1 });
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
  const file = await s.wf.addFile(ws, 'Book.xlsx', await makeXlsx({ S: [[1, 2, 3]] }), 'ana');
  version = file.mainVersionId;
}, PATIENT_TEST_MS);

afterAll(async () => {
  await server.close();
  await s.close();
}, PATIENT_TEST_MS);

const window = (rows: number) =>
  ana.call('GET', `/versions/${version}/sheet-window?sheet=S&rows=${rows}&cols=3`);

/**
 * Ana's tasks in the workers, as the pool counts them (by the person responsible for her account,
 * herself: an administrator made it): all of them busy while this runs.
 */
async function whileBusy(work: () => Promise<void>): Promise<void> {
  const byPerson = (
    s.engine as unknown as {
      byPerson: { add(key: string, n: number): void; get(key: string): number };
    }
  ).byPerson;
  byPerson.add('r:ana', 1);
  expect(byPerson.get('r:ana')).toBe(1);
  try {
    await work();
  } finally {
    byPerson.add('r:ana', -1);
  }
}

it(
  'answers a window already worked out while every task of the person’s is busy',
  async () => {
    expect((await window(10)).status).toBe(200);
    await whileBusy(async () => {
      for (let i = 0; i < 8; i++) expect((await window(10)).status).toBe(200);
    });
  },
  PATIENT_TEST_MS,
);

it(
  'refuses one that needs a task then, asking to try again in a second or two',
  async () => {
    await whileBusy(async () => {
      const refused = await window(11);
      expect(refused.status).toBe(429);
      expect(Number(refused.headers.get('retry-after'))).toBeGreaterThanOrEqual(1);
      expect(Number(refused.headers.get('retry-after'))).toBeLessThanOrEqual(2);
    });
    // and the refusal is not remembered: once a task is free, it is worked out
    expect((await window(11)).status).toBe(200);
  },
  PATIENT_TEST_MS,
);
