/**
 * "Find in this sheet" on a comparison: the grid draws only the part of a sheet in view, so the
 * browser's own find cannot reach the rest. The server searches one compared sheet of both
 * versions (a renamed one under each name), the text each cell shows and its formula, in any
 * letters; it says at most FIND_SHOWN of them and how many there are (up to FIND_COUNT_MOST),
 * keeps the answer for the same search, and lets each person search so often.
 */
import { afterAll, beforeAll, describe, expect, it, vi } from 'vitest';
import {
  FIND_COUNT_MOST,
  FIND_SHOWN,
  FINDS_PER_PERSON,
  type FindInComparison,
} from '../../src/shared/api/versions';
import { makeXlsx } from '../helpers';
import {
  ApiClient,
  openTestServices,
  PATIENT_TEST_MS,
  startTestServer,
  type TestServer,
  type TestServices,
} from './harness';
import { PARSES_PER_MINUTE } from '../../src/server/api';

let s: TestServices;
let ws = 0;
let server: TestServer;
const as: Record<string, ApiClient> = {};
/** the versions compared: the first, and a draft's that changes A1 and renames nothing */
let v = { a: 0, b: 0, doc: 0, other: 0, big: 0, bigNext: 0, was: 0, renamed: 0 };

beforeAll(async () => {
  s = openTestServices();
  server = await startTestServer(s);
  const hash = await s.identity.passwords.hash('a long password');
  for (const id of ['ana', 'out', 'cy']) {
    s.db.users.insertAccount({
      id,
      name: id,
      title: '',
      team: '',
      initials: id[0].toUpperCase(),
      color: '#000',
      email: `${id}@example.com`,
      role: 'member',
      passwordHash: hash,
    });
    as[id] = new ApiClient(server);
    await as[id].call('POST', '/auth/sign-in', {
      json: { email: `${id}@example.com`, password: 'a long password' },
    });
  }
  ws = s.wf.createWorkspace('Deals', '', { members: { ana: 'owner', cy: 'viewer' } }).id;
  const file = await s.wf.addFile(
    ws,
    'Rent.xlsx',
    await makeXlsx({
      S: [
        ['Rent', 100, '=B1*2'],
        ['Rental income', 5, 'other'],
      ],
      Notes: [['Rent too']],
    }),
    'ana',
  );
  const draft = s.wf.startDraft(file.id, 'd', 'ana');
  await s.wf.editDraft(
    draft.id,
    [{ kind: 'set', sheet: 'S', addr: 'A1', input: 'Base RENT' }],
    'v',
    'ana',
  );
  const doc = await s.wf.addFile(
    ws,
    'Lease.docx',
    (await import('node:fs')).readFileSync('examples/Office Lease - as sent to tenant.docx'),
    'ana',
  );
  const other = await s.wf.addFile(ws, 'Other.xlsx', await makeXlsx({ S: [['Rent']] }), 'ana');
  // more matches than are counted on the later side alone: one per row
  const big = await s.wf.addFile(
    ws,
    'Big.xlsx',
    await makeXlsx({ S: Array.from({ length: FIND_COUNT_MOST + 100 }, (_, i) => [`x${i}`]) }),
    'ana',
  );
  const bigDraft = s.wf.startDraft(big.id, 'd', 'ana');
  await s.wf.editDraft(
    bigDraft.id,
    [{ kind: 'set', sheet: 'S', addr: 'B1', input: 'y' }],
    'v',
    'ana',
  );
  // a sheet renamed (S to T) and one removed (Gone)
  const renames = await s.wf.addFile(
    ws,
    'Renames.xlsx',
    await makeXlsx({
      S: [
        ['Rent', 1],
        ['Fees', 2],
        ['Tax', 3],
      ],
      Gone: [['Rent gone']],
    }),
    'ana',
  );
  const renaming = s.wf.startDraft(renames.id, 'r', 'ana');
  await s.wf.addDraftVersion(
    renaming.id,
    await makeXlsx({
      T: [
        ['Rent', 1],
        ['Fees', 2],
        ['Tax', 3],
      ],
    }),
    'renamed',
    'ana',
    'upload',
  );
  v = {
    a: file.mainVersionId,
    b: s.wf.draft(draft.id).headVersionId,
    doc: doc.mainVersionId,
    other: other.mainVersionId,
    big: big.mainVersionId,
    bigNext: s.wf.draft(bigDraft.id).headVersionId,
    was: renames.mainVersionId,
    renamed: s.wf.draft(renaming.id).headVersionId,
  };
}, PATIENT_TEST_MS);

afterAll(async () => {
  await server.close();
  s.close();
}, PATIENT_TEST_MS);

const find = (query: string, who = 'ana', a = v.a, b = v.b) =>
  as[who].call('GET', `/versions/${a}/compare/${b}/find?${query}`);
const found = async (query: string) => {
  const reply = await find(query);
  expect(reply.status, JSON.stringify(reply.json)).toBe(200);
  return reply.json as FindInComparison;
};

describe('finding in a sheet of a comparison', () => {
  it('finds what each cell shows and its formula, on both sides, in any letters', async () => {
    const rent = await found('sheet=S&q=rEnT');
    // each cell once: A1 changed (Rent to Base RENT) and A2 did not, and both match on both sides
    expect(rent).toEqual({
      matches: [
        { side: 'new', r: 1, c: 1, in: 'value' },
        { side: 'new', r: 2, c: 1, in: 'value' },
      ],
      count: 2,
      more: false,
    });
    // a formula, without its "="; the sheet asked for only
    const formula = await found('sheet=S&q=b1*2');
    expect(formula.matches).toEqual([{ side: 'new', r: 1, c: 3, in: 'formula' }]);
    // a cell holding it in what it shows is listed once, as a value
    expect((await found('sheet=S&q=200')).matches).toEqual([
      { side: 'new', r: 1, c: 3, in: 'value' },
    ]);
    expect((await found('sheet=Notes&q=rent')).count).toBe(1);
    expect(await found('sheet=S&q=nowhere')).toEqual({ matches: [], count: 0, more: false });
  });

  it('counts a cell once: on the later side, or the earlier only where the later has no match for it', async () => {
    const file = await s.wf.addFile(
      ws,
      'Pairs.xlsx',
      await makeXlsx({
        S: [
          ['R5C1', 'id1'],
          ['R5C1', 'id2'],
          ['Rent old', 'id3'],
          ['gone R5C1', 'id4'],
          ['R5C1 here', 'id5'],
          ['keep', 'id6'],
        ],
      }),
      'ana',
    );
    const draft = s.wf.startDraft(file.id, 'd', 'ana');
    // a row inserted at the top, id4's deleted, id3's and id5's changed
    await s.wf.addDraftVersion(
      draft.id,
      await makeXlsx({
        S: [
          ['top', 'id0'],
          ['R5C1', 'id1'],
          ['R5C1', 'id2'],
          ['Rent new', 'id3'],
          ['now other', 'id5'],
          ['keep', 'id6'],
        ],
      }),
      'v',
      'ana',
      'upload',
    );
    const [a, b] = [file.mainVersionId, s.wf.draft(draft.id).headVersionId];
    const answer = async (q: string) => {
      const reply = await find(`sheet=S&q=${encodeURIComponent(q)}`, 'ana', a, b);
      expect(reply.status, JSON.stringify(reply.json)).toBe(200);
      return reply.json as FindInComparison;
    };
    // unchanged cells once, as the later side's; the deleted row's, and the cell whose new
    // value no longer matches, on the earlier side
    expect(await answer('r5c1')).toEqual({
      matches: [
        { side: 'new', r: 2, c: 1, in: 'value' },
        { side: 'new', r: 3, c: 1, in: 'value' },
        { side: 'old', r: 4, c: 1, in: 'value' },
        { side: 'old', r: 5, c: 1, in: 'value' },
      ],
      count: 4,
      more: false,
    });
    // a changed cell matching on both sides is one match, the later side's
    expect(await answer('rent')).toEqual({
      matches: [{ side: 'new', r: 4, c: 1, in: 'value' }],
      count: 1,
      more: false,
    });
  });

  it('folds letters as a find in the browser does: İ is i, ß is ss, é is e', async () => {
    const file = await s.wf.addFile(
      ws,
      'Places.xlsx',
      await makeXlsx({ S: [['İstanbul office'], ['Hauptstraße 5'], ['Café lease'], ['ΣΟΦΟΣ']] }),
      'ana',
    );
    const draft = s.wf.startDraft(file.id, 'd', 'ana');
    await s.wf.editDraft(
      draft.id,
      [{ kind: 'set', sheet: 'S', addr: 'B1', input: '1' }],
      'v',
      'ana',
    );
    const [a, b] = [file.mainVersionId, s.wf.draft(draft.id).headVersionId];
    const rows = async (q: string) => {
      const reply = await find(`sheet=S&q=${encodeURIComponent(q)}`, 'ana', a, b);
      expect(reply.status, JSON.stringify(reply.json)).toBe(200);
      return (reply.json as FindInComparison).matches
        .filter((m) => m.side === 'new')
        .map((m) => m.r);
    };
    expect(await rows('istanbul')).toEqual([1]);
    expect(await rows('ISTANBUL')).toEqual([1]);
    expect(await rows('strasse')).toEqual([2]);
    expect(await rows('STRAẞE')).toEqual([2]);
    expect(await rows('cafe')).toEqual([3]);
    expect(await rows('σοφος')).toEqual([4]);
  });

  it('says at most so many, and how many there are', async () => {
    const reply = await find('sheet=S&q=x', 'ana', v.big, v.bigNext);
    const answer = reply.json as FindInComparison;
    expect(answer.matches).toHaveLength(FIND_SHOWN);
    expect(answer.matches.every((m) => m.side === 'new')).toBe(true);
    expect(answer.count).toBe(FIND_COUNT_MOST);
    expect(answer.more).toBe(true);
  });

  it('searches a renamed sheet under each name, and a removed one by its old name', async () => {
    const renamed = await find('sheet=T&q=rent', 'ana', v.was, v.renamed);
    expect(renamed.status, JSON.stringify(renamed.json)).toBe(200);
    expect((renamed.json as FindInComparison).matches).toEqual([
      { side: 'new', r: 1, c: 1, in: 'value' },
    ]);
    const gone = await find('sheet=Gone&q=rent', 'ana', v.was, v.renamed);
    expect((gone.json as FindInComparison).matches).toEqual([
      { side: 'old', r: 1, c: 1, in: 'value' },
    ]);
    // the old name of a sheet that is still there, renamed, is not a sheet of the comparison
    expect((await find('sheet=S&q=rent', 'ana', v.was, v.renamed)).status).toBe(404);
  });

  it('refuses a sheet neither side has, a document, versions of two files, and odd queries', async () => {
    expect((await find('sheet=Nope&q=rent')).status).toBe(404);
    expect((await find('sheet=S&q=rent', 'ana', v.doc, v.doc)).status).toBe(400);
    expect((await find('sheet=S&q=rent', 'ana', v.a, v.other)).status).toBe(400);
    for (const query of ['sheet=S&q=', `sheet=S&q=${'x'.repeat(201)}`, 'q=rent'])
      expect((await find(query)).status, query).toBe(400);
  });

  it('is for those who may read the workspace only', async () => {
    const refused = await find('sheet=S&q=rent', 'out');
    expect([403, 404]).toContain(refused.status);
    expect(JSON.stringify(refused.json)).not.toContain('Rental');
  });

  it('works out a search once, whatever its letters, and lets each person search so often', async () => {
    const spy = vi.spyOn(s.engine, 'run');
    try {
      for (const q of ['income', 'INCOME', 'Income']) await found(`sheet=S&q=${q}`);
      expect(spy.mock.calls.filter(([name]) => name === 'findInComparison')).toHaveLength(1);
    } finally {
      spy.mockRestore();
    }
    expect(FINDS_PER_PERSON.max).toBeGreaterThan(0);
    expect(() => {
      for (;;) s.identity.limits.finds.take('user:ana');
    }).toThrow('Too many searches');
    const refused = await find('sheet=S&q=rent');
    expect(refused.status).toBe(429);
    expect(refused.headers.get('retry-after')).toMatch(/^\d+$/);
  });

  it('counts each workbook it had to parse again as a share of the limit', async () => {
    // two versions the engine keeps no parse of: the first search parses both
    const file = await s.wf.addFile(ws, 'Fresh.xlsx', await makeXlsx({ S: [['Rent', 1]] }), 'ana');
    const draft = s.wf.startDraft(file.id, 'd', 'ana');
    await s.wf.editDraft(
      draft.id,
      [{ kind: 'set', sheet: 'S', addr: 'B1', input: '2' }],
      'v',
      'ana',
    );
    const [a, b] = [file.mainVersionId, s.wf.draft(draft.id).headVersionId];
    // saving the draft parsed both: the engine forgets every file it kept
    (
      s.wf.engine as unknown as { ctx: { models: { cache: { clear(): void } } } }
    ).ctx.models.cache.clear();
    expect((await find('sheet=S&q=rent', 'cy', a, b)).status).toBe(200);
    // that one counted as itself and two parses, each a sixth of a minute's searches
    const parse = Math.ceil(FINDS_PER_PERSON.max / PARSES_PER_MINUTE);
    const left = FINDS_PER_PERSON.max - 1 - 2 * parse;
    for (let i = 0; i < left; i++)
      expect((await find(`sheet=S&q=nowhere${i}`, 'cy', a, b)).status).toBe(200);
    expect((await find('sheet=S&q=one more', 'cy', a, b)).status).toBe(429);
  });
});
