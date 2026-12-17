/**
 * Every answer stays under a fixed size, however many conflicts a merge has
 * and however long the text in its cells. A conflict's values are clipped
 * (the whole of one is fetched on its own), the merge preview pages its
 * conflicts, the evidence pack shows the first entries of each list with
 * how many there are, and the merge's event keeps counts, not every
 * decision. The two files are the server review's: many short conflicting
 * cells, and rows of very long text.
 */
import { afterEach, describe, expect, it } from 'vitest';
import {
  CONFLICTS_PAGE,
  ENTRIES_SHOWN,
  LINES_SHOWN,
  TEXT_SHOWN,
} from '../../src/shared/api/bounds';
import { clipText } from '../../src/server/bounds';
import { evidenceKey } from '../../src/server/evidence';
import { verifyEvidence } from '../../src/engine/evidence';
import { checkEvidenceList, type EvidenceListPage } from '../../src/shared/api/evidence-digest';
import { decisionsToken } from '../../src/shared/api/change-requests';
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

let s: TestServices | undefined;
let server: TestServer | undefined;
afterEach(async () => {
  await server?.close();
  await s?.close();
  server = undefined;
  s = undefined;
}, PATIENT_TEST_MS);

const KB = 1024;
/** the most any one answer may be, whatever the files */
const MOST = { page: 256 * KB, preview: 1024 * KB, refusal: 1024 * KB, evidence: 4096 * KB };

/** A sheet of `n` cells, `cols` to a row; every third is the side's own (`own(i)`), the rest as at the start. */
function book(n: number, cols: number, own: (i: number) => string | null): Spec {
  const rows: string[][] = [];
  for (let i = 0; i < n; i++) {
    const row = Math.floor(i / cols);
    rows[row] ??= [];
    rows[row].push(own(i) ?? `b${i}`);
  }
  return { S: rows };
}

/** many short conflicting cells (the review's p10, at 20,000 cells: 6,667 conflicts) */
const shortCells = (side: string) =>
  book(20_000, 50, (i) => (side !== 'base' && i % 3 === 0 ? `${side}${i}` : null));
/** rows of very long text (the review's p11, at 2,100 cells of which 700 hold 32,000 characters) */
const longText = (side: string) =>
  book(2100, 20, (i) => (i % 3 === 0 ? side.padEnd(32_000, 'x') : null));

interface Conflict {
  id: string;
  clipped?: true;
  label?: string;
  description: string;
  allowCustom?: boolean;
  resolution?: string;
  base?: { text: string };
  main?: { text: string };
  branch?: { text: string };
  options: Array<{ key: string; label: string; lines?: string[] }>;
}
interface Preview {
  conflicts: Conflict[];
  conflictCount: number;
  conflictsFrom: number;
  decided: number;
  unresolved: number;
  decisions: string;
  mainVersionId: number;
  draftVersionId: number;
}

/** The same entry with one value changed: a string, or the first string inside it. */
function alter(entry: unknown): unknown {
  if (typeof entry === 'string') return `${entry}!`;
  if (Array.isArray(entry)) return entry.length ? [alter(entry[0]), ...entry.slice(1)] : ['!'];
  if (entry && typeof entry === 'object') {
    const [key, value] = Object.entries(entry)[0] ?? ['x', null];
    return { ...entry, [key]: typeof value === 'string' ? `${value}!` : alter(value) };
  }
  return `${String(entry)}!`;
}

/** Every string in `value`, wherever it is. */
function strings(value: unknown): string[] {
  if (typeof value === 'string') return [value];
  if (Array.isArray(value)) return value.flatMap(strings);
  if (value && typeof value === 'object') return Object.values(value).flatMap(strings);
  return [];
}

/** At most TEXT_SHOWN characters in any string; at most LINES_SHOWN lines in any option. */
function clippedAll(conflicts: Conflict[]) {
  for (const conflict of conflicts) {
    for (const text of strings(conflict)) expect([...text].length).toBeLessThanOrEqual(TEXT_SHOWN);
    for (const option of conflict.options)
      expect(option.lines?.length ?? 0).toBeLessThanOrEqual(LINES_SHOWN);
  }
}

/** Main and an approved draft that both changed the sheet, Main's merged; Vera, an owner, signed in. */
async function conflicted(sheet: (side: string) => Spec) {
  const services = openTestServices();
  s = services;
  const { wf } = services;
  addPeople(services, [['ana', 'Ana', 'Analyst']]);
  services.db.users.insertAccount({
    id: 'vp',
    name: 'Vera',
    title: 'VP',
    team: '',
    initials: 'V',
    color: '#000',
    email: 'vera@example.com',
    role: 'member',
    passwordHash: await services.identity.passwords.hash('a long password'),
  });
  const ws = wf.createWorkspace('T', '', { members: { ana: 'owner', vp: 'owner' } });
  const file = await wf.addFile(ws.id, 'Book.xlsx', await makeXlsx(sheet('base')), 'ana');
  const crs: Array<{ id: number }> = [];
  for (const side of ['main-side-', 'draft-side-']) {
    const draft = wf.startDraft(file.id, side, 'ana');
    await wf.addDraftVersion(
      draft.id,
      await makeXlsx(sheet(side)),
      side,
      'ana',
      'upload',
      'x.xlsx',
    );
    const cr = await wf.openChangeRequest(draft.id, side, '', [], 'ana');
    wf.review(cr.id, 'approved', '', 'vp', wf.draft(draft.id).headVersionId);
    crs.push(cr);
  }
  await wf.merge(crs[0].id, {}, 'vp');
  server = await startTestServer(services);
  const vera = new ApiClient(server);
  await vera.call('POST', '/auth/sign-in', {
    json: { email: 'vera@example.com', password: 'a long password' },
  });
  return { services, vera, crId: crs[1].id };
}

/** The answer's body, held to `most` bytes, and its JSON. */
async function within<T>(
  reply: Promise<{ status: number; bytes: Uint8Array; json?: unknown }>,
  most: number,
  status = 200,
) {
  const answer = await reply;
  expect(answer.status, JSON.stringify(answer.json).slice(0, 300)).toBe(status);
  expect(answer.bytes.length).toBeLessThan(most);
  return answer.json as T;
}

describe.each([
  ['many short conflicting cells', shortCells],
  ['rows of very long text', longText],
])('a merge of %s', (_name, sheet) => {
  it(
    'answers every page, preview, record and pack under a fixed size',
    { timeout: 180_000 },
    async () => {
      const { services, vera, crId } = await conflicted(sheet);
      await within(vera.call('GET', `/change-requests/${crId}`), MOST.page);

      // the preview, a page of conflicts at a time, each clipped, with how many in all
      const preview = (resolutions: Record<string, string>, conflictsFrom = 0) =>
        within<Preview>(
          vera.call('POST', `/change-requests/${crId}/merge-preview`, {
            json: { resolutions, conflictsFrom },
          }),
          MOST.preview,
        );
      const first = await preview({});
      expect(first.conflictCount).toBeGreaterThan(0);
      expect(first.conflicts.length).toBe(Math.min(CONFLICTS_PAGE, first.conflictCount));
      expect(first.decided).toBe(0);
      expect(first.unresolved).toBe(first.conflictCount);
      const all: Conflict[] = [];
      for (let from = 0; from < first.conflictCount; from += CONFLICTS_PAGE) {
        const page = await preview({}, from);
        expect(page.conflictsFrom).toBe(from);
        clippedAll(page.conflicts);
        all.push(...page.conflicts);
      }
      expect(new Set(all.map((c) => c.id)).size).toBe(first.conflictCount);

      // one conflict whole, on its own
      const clipped = all.find((c) => c.clipped) ?? all[0];
      const whole = await within<{ state: string; conflict: Conflict }>(
        vera.call('GET', `/change-requests/${crId}/conflicts/${encodeURIComponent(clipped.id)}`),
        MOST.preview,
      );
      expect(whole.state).toBe('open');
      expect(whole.conflict.id).toBe(clipped.id);
      expect(whole.conflict.clipped).toBeUndefined();
      if (clipped.clipped)
        expect(JSON.stringify(whole.conflict).length).toBeGreaterThan(
          JSON.stringify(clipped).length,
        );

      // merging undecided is refused, naming a page of the conflicts, with how many
      const refusal = await within<{ conflicts: Conflict[]; conflictCount: number }>(
        vera.call('POST', `/change-requests/${crId}/merge`, {
          json: {
            resolutions: {},
            mainVersionId: first.mainVersionId,
            draftVersionId: first.draftVersionId,
          },
        }),
        MOST.refusal,
        409,
      );
      expect(refusal.conflictCount).toBe(first.conflictCount);
      expect(refusal.conflicts.length).toBeLessThanOrEqual(CONFLICTS_PAGE);
      clippedAll(refusal.conflicts);

      // a decision no conflict offers, for every one: the refusal names a page of them, with how many
      const wrong = await within<{ fields: unknown[]; fieldCount: number }>(
        vera.call('POST', `/change-requests/${crId}/merge-preview`, {
          json: { resolutions: Object.fromEntries(all.map((c) => [c.id, 'nope'])) },
        }),
        64 * KB,
        400,
      );
      expect(wrong.fields.length).toBe(Math.min(CONFLICTS_PAGE, first.conflictCount));
      expect(wrong.fieldCount).toBe(first.conflictCount);

      // a typed decision is shown clipped, as every other text is
      const typed = all.find((c) => c.allowCustom);
      expect(typed, 'a conflict that takes typed text').toBeDefined();
      if (typed) {
        const long = `custom:${'y'.repeat(TEXT_SHOWN * 3)}`;
        const shown = (await preview({ [typed.id]: long })).conflicts.find(
          (c) => c.id === typed.id,
        );
        expect(shown?.resolution).toBeDefined();
        expect([...(shown?.resolution ?? '')].length).toBeLessThanOrEqual(TEXT_SHOWN);
        expect(shown?.clipped).toBe(true);
      }

      // every decision counts toward the token, not only a page's
      const resolutions = Object.fromEntries(
        all.map((c) => [c.id, (c.options.find((o) => o.key === 'branch') ?? c.options[0]).key]),
      );
      const decided = await preview(resolutions);
      expect(decided.decided).toBe(first.conflictCount);
      expect(decided.unresolved).toBe(0);
      expect(decided.decisions).toBe(decisionsToken(resolutions));
      // and is as long however many decisions it names
      expect(decided.decisions.length).toBe(decisionsToken({}).length);

      const merged = await vera.call('POST', `/change-requests/${crId}/merge`, {
        json: {
          resolutions,
          mainVersionId: decided.mainVersionId,
          draftVersionId: decided.draftVersionId,
        },
      });
      expect(merged.status, JSON.stringify(merged.json).slice(0, 300)).toBe(200);

      // the merge's event keeps counts and a digest of the decisions, not each one
      const event = services.db.events.ofChangeRequest(crId).find((e) => e.type === 'cr.merged');
      expect(event?.data?.length ?? 0).toBeLessThan(KB);
      const data = JSON.parse(event?.data ?? '{}');
      expect(data.conflictsResolved).toBe(first.conflictCount);
      expect(data.resolutions).toBeUndefined();
      expect(data.decisionsDigest).toMatch(/^[a-f0-9]{64}$/);

      const page = await within<{ mergeRecord: unknown; timeline: unknown }>(
        vera.call('GET', `/change-requests/${crId}`),
        MOST.page,
      );
      expect(JSON.stringify(page.mergeRecord).length).toBeLessThan(64 * KB);
      await within(vera.call('GET', `/change-requests/${crId}/timeline`), MOST.page);

      // the pack: the first entries of each list, clipped, with how many in all
      const pack = await within<{
        conflicts: Array<{ id?: string }>;
        whatChanged: Record<string, unknown>;
        cut?: Record<string, number>;
        cutDigests?: Record<string, string>;
      }>(vera.call('GET', `/change-requests/${crId}/evidence`), MOST.evidence);
      expect(pack.conflicts.length).toBe(Math.min(ENTRIES_SHOWN, first.conflictCount));
      if (first.conflictCount > ENTRIES_SHOWN)
        expect(pack.cut?.conflicts).toBe(first.conflictCount);
      for (const text of strings(pack.conflicts))
        expect([...text].length).toBeLessThanOrEqual(TEXT_SHOWN);
      for (const list of Object.values(pack.whatChanged))
        if (Array.isArray(list)) expect(list.length).toBeLessThanOrEqual(ENTRIES_SHOWN);
      for (const text of strings(pack.whatChanged))
        expect([...text].length).toBeLessThanOrEqual(TEXT_SHOWN);

      // and every entry of every list it cut, a page at a time: the pack is complete
      expect(Object.keys(pack.cut ?? {})).toContain('conflicts');
      // the signed pack vouches for every entry: a digest of each whole list it cut
      expect(verifyEvidence(pack, evidenceKey(services.db).publicKey)).toMatchObject({ ok: true });
      expect(Object.keys(pack.cutDigests ?? {}).toSorted()).toEqual(
        Object.keys(pack.cut ?? {}).toSorted(),
      );
      for (const [section, total] of Object.entries(pack.cut ?? {})) {
        const entries: unknown[] = [];
        const pages: EvidenceListPage[] = [];
        for (let from = 0; from < total; from += ENTRIES_SHOWN) {
          const listed = await within<EvidenceListPage>(
            vera.call(
              'GET',
              `/change-requests/${crId}/evidence/list?section=${encodeURIComponent(section)}&from=${from}`,
            ),
            MOST.evidence,
          );
          expect(listed).toMatchObject({ section, from, count: total });
          expect(listed.entries.length).toBe(Math.min(ENTRIES_SHOWN, total - from));
          for (const text of strings(listed.entries))
            expect([...text].length).toBeLessThanOrEqual(TEXT_SHOWN);
          entries.push(...listed.entries);
          pages.push(listed);
        }
        expect(entries, section).toHaveLength(total);
        // the pages loaded check against the signed digest; altering any entry or hash breaks it
        const digest = pack.cutDigests?.[section] ?? '';
        expect(digest).toMatch(/^[0-9a-f]{64}$/);
        expect(await checkEvidenceList(pages, digest, total), section).toMatchObject({ ok: true });
        for (const at of [0, pages.length - 1]) {
          const loaded = pages[at];
          const index = loaded.entries.findIndex((_, i) => !loaded.clipped.includes(i));
          if (index >= 0) {
            const altered = structuredClone(pages);
            altered[at].entries[index] = alter(altered[at].entries[index]);
            expect((await checkEvidenceList(altered, digest, total)).ok, `${section} entry`).toBe(
              false,
            );
          }
          const reHashed = structuredClone(pages);
          reHashed[at].hashes[0] = '0'.repeat(64);
          expect((await checkEvidenceList(reHashed, digest, total)).ok, `${section} hash`).toBe(
            false,
          );
        }
        // an entry shown clipped is checked as shown: altered, or every entry replaced and marked
        // clipped, the pages are not the signed list's
        const clippedAt = pages.findIndex((p) => p.clipped.length > 0);
        if (clippedAt >= 0) {
          const altered = structuredClone(pages);
          const index = altered[clippedAt].clipped[0];
          altered[clippedAt].entries[index] = alter(altered[clippedAt].entries[index]);
          expect((await checkEvidenceList(altered, digest, total)).ok, `${section} clip`).toBe(
            false,
          );
        }
        const forged = pages.map((p) => ({
          ...p,
          entries: p.entries.map(() => ({ forged: true })),
          clipped: p.entries.map((_, i) => i),
        }));
        expect((await checkEvidenceList(forged, digest, total)).ok, `${section} forged`).toBe(
          false,
        );
        // and a page left out is not the whole list
        if (pages.length > 1)
          expect((await checkEvidenceList(pages.slice(1), digest, total)).ok).toBe(false);
        // the first page is the pack's own list
        if (section === 'conflicts') {
          expect(entries.slice(0, ENTRIES_SHOWN)).toEqual(pack.conflicts);
          const ids = entries.map((c) => (c as { id: string }).id);
          expect(new Set(ids).size).toBe(first.conflictCount);
          expect(new Set(ids)).toEqual(new Set(Object.keys(resolutions)));
        }
      }
      // past the end: nothing more; a list the pack does not have: not found
      const past = await vera.call(
        'GET',
        `/change-requests/${crId}/evidence/list?section=conflicts&from=${first.conflictCount}`,
      );
      expect(past.json).toMatchObject({ count: first.conflictCount, entries: [] });
      const none = await vera.call('GET', `/change-requests/${crId}/evidence/list?section=nope`);
      expect(none.status).toBe(404);

      // a decision whole, on its own, after the merge
      const id = pack.conflicts[0].id ?? '';
      const decision = await within<{ state: string; decision: { decision: string } }>(
        vera.call('GET', `/change-requests/${crId}/conflicts/${encodeURIComponent(id)}`),
        MOST.preview,
      );
      expect(decision.state).toBe('merged');
      expect(decision.decision.decision).toBe(resolutions[id]);
    },
  );
});

describe('a clipped value', () => {
  it('keeps whole characters, and is as it was when short enough', () => {
    const wide = '😀'.repeat(TEXT_SHOWN + 5);
    const clipped = clipText(wide);
    expect([...clipped]).toHaveLength(TEXT_SHOWN);
    expect(clipped.endsWith('😀…')).toBe(true);
    expect(clipped).not.toMatch(/[\uD800-\uDBFF](?![\uDC00-\uDFFF])/);
    const exact = '😀'.repeat(TEXT_SHOWN);
    expect(clipText(exact)).toBe(exact);
    expect(clipText('short')).toBe('short');
  });
});
