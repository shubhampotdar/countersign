/**
 * Scrolling through a large comparison when the workers keep no file between asks (a model cache
 * smaller than one parsed file): every window reads its file again, and each counts against the
 * files one person may have read again (PARSES_PER_PERSON). Scrolling at the busiest pace
 * measured for both sides together (docs/api.md, "Limits") stays well inside it.
 */
import { afterAll, beforeAll, expect, it } from 'vitest';
import { PARSES_PER_PERSON } from '../../src/shared/api/versions';
import { makeXlsx } from '../helpers';
import {
  ApiClient,
  openTestServices,
  PATIENT_TEST_MS,
  startTestServer,
  type TestServer,
  type TestServices,
} from './harness';

/** Sheet windows a minute, both sides together, at the busiest measured (docs/api.md). */
const BUSIEST_WINDOWS = 65;

let s: TestServices;
let server: TestServer;
const ana = { client: undefined as unknown as ApiClient };
let versions = { a: 0, b: 0 };

beforeAll(async () => {
  // a real worker that keeps nothing: every window parses its file again
  s = openTestServices({}, { modelCacheBytes: 1 });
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
  ana.client = new ApiClient(server);
  await ana.client.call('POST', '/auth/sign-in', {
    json: { email: 'ana@example.com', password: 'a long password' },
  });
  const ws = s.wf.createWorkspace('Deals', '', { members: { ana: 'owner' } }).id;
  const rows = Array.from({ length: 3000 }, (_, i) => [`Unit ${i + 1}`, i * 10, i * 3, 'note']);
  const file = await s.wf.addFile(ws, 'Rent roll.xlsx', await makeXlsx({ Roll: rows }), 'ana');
  const draft = s.wf.startDraft(file.id, 'd', 'ana');
  await s.wf.editDraft(
    draft.id,
    [{ kind: 'set', sheet: 'Roll', addr: 'B1500', input: '1' }],
    'v',
    'ana',
  );
  versions = { a: file.mainVersionId, b: s.wf.draft(draft.id).headVersionId };
}, PATIENT_TEST_MS);

afterAll(async () => {
  await server.close();
  await s.close();
}, PATIENT_TEST_MS);

it(
  'lets one person scroll a large comparison at the busiest pace, each window read afresh',
  async () => {
    const parses = s.identity.limits.parses as unknown as {
      windows: Map<string, { count: number }>;
    };
    // a minute of scrolling, one side and then the other, every window a new place
    for (let n = 0; n < BUSIEST_WINDOWS; n++) {
      const id = n % 2 ? versions.b : versions.a;
      const reply = await ana.client.call(
        'GET',
        `/versions/${id}/sheet-window?row=${1 + Math.floor(n / 2) * 40}&rows=40&cols=4`,
      );
      expect(reply.status, JSON.stringify(reply.json)).toBe(200);
    }
    // every window read its file again, and that was counted
    const counted = parses.windows.get('user:ana')?.count ?? 0;
    expect(counted).toBeGreaterThanOrEqual(BUSIEST_WINDOWS);
    // with room to spare, as every limit has over the busiest use measured: twice it is let in
    expect(2 * counted).toBeLessThanOrEqual(PARSES_PER_PERSON.max);
  },
  PATIENT_TEST_MS * 3,
);
