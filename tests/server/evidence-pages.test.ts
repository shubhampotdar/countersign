/**
 * A page of a list the evidence pack cut costs a page of work, however long the list: it works
 * out that one list, hashes only its own entries, signs nothing, and reads a merge's decisions
 * a page at a time. Each person may ask for so many pages a minute.
 */
import { afterAll, beforeAll, describe, expect, it, vi } from 'vitest';
import { ENTRIES_SHOWN } from '../../src/shared/api/bounds';
import {
  EVIDENCE_PACKS_PER_PERSON,
  EVIDENCE_PAGES_PER_PERSON,
} from '../../src/shared/api/evidence';
import { verifyEvidence } from '../../src/engine/evidence';
import { evidenceKey } from '../../src/server/evidence';
import { checkEvidenceList, type EvidenceListPage } from '../../src/shared/api/evidence-digest';
import type * as EvidenceModule from '../../src/engine/evidence';
import { makeXlsx, type Spec } from '../helpers';
import {
  addPeople,
  ApiClient,
  openTestServices,
  startTestServer,
  type TestServer,
  type TestServices,
  PATIENT_TEST_MS,
} from './harness';

// how often the pack's canonical form is worked out, and how often a pack is signed
const work = vi.hoisted(() => ({ canonical: 0, signed: 0 }));
vi.mock('../../src/engine/evidence', async (importOriginal) => {
  const real = await importOriginal<typeof EvidenceModule>();
  return {
    ...real,
    canonicalJson: (value: unknown) => {
      work.canonical += 1;
      return real.canonicalJson(value);
    },
    signEvidence: (...args: Parameters<typeof real.signEvidence>) => {
      work.signed += 1;
      return real.signEvidence(...args);
    },
  };
});

/** 1,800 cells, 50 to a row, every third the side’s own: hundreds of conflicts and changed cells */
function book(side: string): Spec {
  const rows: string[][] = [];
  for (let i = 0; i < 1800; i++) {
    const row = Math.floor(i / 50);
    rows[row] ??= [];
    rows[row].push(side !== 'base' && i % 3 === 0 ? `${side}${i}` : `b${i}`);
  }
  return { S: rows };
}

let s: TestServices;
let server: TestServer;
let crId = 0;
const people: Record<string, ApiClient> = {};

beforeAll(async () => {
  s = openTestServices();
  const { wf } = s;
  addPeople(s, [['ana', 'Ana', 'Analyst']]);
  for (const id of ['vera', 'otto', 'rita'])
    s.db.users.insertAccount({
      id,
      name: id,
      title: '',
      team: '',
      initials: id[0].toUpperCase(),
      color: '#000',
      email: `${id}@example.com`,
      role: 'member',
      passwordHash: await s.identity.passwords.hash('a long password'),
    });
  const ws = wf.createWorkspace('W', '', {
    members: { ana: 'owner', vera: 'owner', otto: 'owner', rita: 'owner' },
  });
  const file = await wf.addFile(ws.id, 'Book.xlsx', await makeXlsx(book('base')), 'ana');
  const draft = wf.startDraft(file.id, 'draft', 'ana');
  const other = wf.startDraft(file.id, 'other', 'ana');
  await wf.addDraftVersion(other.id, await makeXlsx(book('main')), 'm', 'ana', 'upload', 'm.xlsx');
  await wf.addDraftVersion(draft.id, await makeXlsx(book('draft')), 'd', 'ana', 'upload', 'd.xlsx');
  const first = await wf.openChangeRequest(other.id, 'first', '', [], 'ana');
  wf.review(first.id, 'approved', '', 'vera', wf.draft(other.id).headVersionId);
  await wf.merge(first.id, {}, 'vera');
  const cr = await wf.openChangeRequest(draft.id, 'second', '', [], 'ana');
  wf.review(cr.id, 'approved', '', 'vera', wf.draft(draft.id).headVersionId);
  const plan = await wf.computeMerge(cr.id);
  expect(plan.conflicts.length).toBeGreaterThan(2 * ENTRIES_SHOWN);
  await wf.merge(cr.id, Object.fromEntries(plan.conflicts.map((c) => [c.id, 'main'])), 'vera');
  crId = cr.id;
  server = await startTestServer(s);
  for (const id of ['vera', 'otto', 'rita']) {
    people[id] = new ApiClient(server);
    await people[id].call('POST', '/auth/sign-in', {
      json: { email: `${id}@example.com`, password: 'a long password' },
    });
  }
}, 120_000);

afterAll(async () => {
  await server.close();
  await s.close();
}, PATIENT_TEST_MS);

/** the first page of the decided conflicts, as one person asks for it */
const firstPage = (who: string) =>
  people[who].call('GET', `/change-requests/${crId}/evidence/list?section=conflicts&from=0`);

/** A pack without what differs each time it is made: when, and its signature. */
function same(pack: unknown): Record<string, unknown> {
  const { generatedAt: _at, signature: _signature, ...rest } = pack as Record<string, unknown>;
  return rest;
}

describe('the evidence pack read again', () => {
  it('hashes none of its long lists again, nor reads every decision, and is signed afresh', async () => {
    const read = () => people.otto.call('GET', `/change-requests/${crId}/evidence`);
    const first = await read();
    expect(first.status).toBe(200);
    const stored = s.db.merges.succeeded(crId)?.decisions ?? '';
    const parse = vi.spyOn(JSON, 'parse');
    work.canonical = 0;
    work.signed = 0;
    try {
      const again = await read();
      expect(again.status).toBe(200);
      expect(work).toEqual({ canonical: 0, signed: 1 });
      expect(parse.mock.calls.some(([text]) => text === stored)).toBe(false);
      const { publicKey } = evidenceKey(s.db);
      for (const pack of [first.json, again.json])
        expect(verifyEvidence(pack, publicKey)).toMatchObject({ ok: true });
      expect(same(again.json)).toEqual(same(first.json));
    } finally {
      parse.mockRestore();
    }
  });

  it('is asked for so many times a minute by each person', async () => {
    // the first test asked for two
    for (let i = 2; i < EVIDENCE_PACKS_PER_PERSON.max; i++)
      expect((await people.otto.call('GET', `/change-requests/${crId}/evidence`)).status).toBe(200);
    const refused = await people.otto.call('GET', `/change-requests/${crId}/evidence`);
    expect(refused.status).toBe(429);
    expect(refused.headers.get('retry-after')).toMatch(/^\d+$/);
  });
});

describe('a page of a list the evidence pack cut', () => {
  it('works out only that list, hashing its own entries and signing nothing', async () => {
    const pack = (await people.vera.call('GET', `/change-requests/${crId}/evidence`)).json as {
      cut: Record<string, number>;
    };
    expect(pack.cut.conflicts).toBeGreaterThan(2 * ENTRIES_SHOWN);
    expect(pack.cut['whatChanged.cells']).toBeGreaterThan(2 * ENTRIES_SHOWN);
    const stored = s.db.merges.succeeded(crId)?.decisions ?? '';
    const parse = vi.spyOn(JSON, 'parse');
    try {
      for (const section of ['conflicts', 'whatChanged.cells']) {
        work.canonical = 0;
        work.signed = 0;
        const reply = await people.vera.call(
          'GET',
          `/change-requests/${crId}/evidence/list?section=${section}&from=${ENTRIES_SHOWN}`,
        );
        expect(reply.status, JSON.stringify(reply.json).slice(0, 300)).toBe(200);
        const page = reply.json as EvidenceListPage;
        expect(page.entries).toHaveLength(ENTRIES_SHOWN);
        expect(page.count).toBe(pack.cut[section]);
        expect({ section, ...work }).toEqual({ section, canonical: ENTRIES_SHOWN, signed: 0 });
      }
      // a merge's decisions are read a page at a time, never the whole list it kept
      expect(parse.mock.calls.some(([text]) => text === stored)).toBe(false);
    } finally {
      parse.mockRestore();
    }
  });

  it('is asked for so many times a minute by each person', async () => {
    // the first test asked for two
    for (let i = 2; i < EVIDENCE_PAGES_PER_PERSON.max; i++)
      expect((await firstPage('vera')).status).toBe(200);
    const refused = await firstPage('vera');
    expect(refused.status).toBe(429);
    expect(refused.headers.get('retry-after')).toMatch(/^\d+$/);
    expect(JSON.stringify(refused.json)).toContain('Try again in');
    expect((await firstPage('otto')).status).toBe(200);
  });
});

describe('a decider who renames themself after the merge', () => {
  it('leaves the evidence as it was: names as they were when decided, every page matching', async () => {
    const pack = async () =>
      (await people.rita.call('GET', `/change-requests/${crId}/evidence`)).json as {
        cut: Record<string, number>;
        cutDigests: Record<string, string>;
      };
    // read once, so whatever is kept of it is kept
    const before = await pack();
    const renamed = await people.vera.call('PATCH', '/me', {
      json: { name: 'Vera Patel', title: 'VP Finance' },
    });
    expect(renamed.status).toBe(200);
    const after = await pack();
    expect(after.cutDigests.conflicts).toBe(before.cutDigests.conflicts);
    const pages: EvidenceListPage[] = [];
    for (let from = 0; from < after.cut.conflicts; from += ENTRIES_SHOWN) {
      const reply = await people.rita.call(
        'GET',
        `/change-requests/${crId}/evidence/list?section=conflicts&from=${from}`,
      );
      pages.push(reply.json as EvidenceListPage);
    }
    expect(
      await checkEvidenceList(pages, after.cutDigests.conflicts, after.cut.conflicts),
    ).toMatchObject({ ok: true });
    expect((pages[0].entries[0] as { decidedBy: unknown }).decidedBy).toEqual({
      id: 'vera',
      name: 'vera',
      title: '',
    });
  });
});
