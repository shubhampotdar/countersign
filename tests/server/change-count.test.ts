/**
 * The number of changes the API gives is the engine's, the number of entries
 * its comparison lists (review 9, item 6). The web reviewer saw "Changes 0 /
 * No changes" beside a grid showing an inserted column: the server counted
 * changes itself, from fields of its own choosing, and missed tables, sheets
 * added or renamed, and what the comparison names as "also different".
 *
 * Guard: for real pairs (a table grown, a sheet renamed or added, an empty
 * column inserted, a width changed, a document only reformatted), the count
 * on the draft, the change request, the list of requests, the file's versions
 * and the evidence pack equals what the whole comparison lists, counted here
 * apart from the engine; and it is 0 only when the comparison lists nothing.
 *
 * And every other number a page shows of a comparison (the tenth review):
 * the contract declares each count the engine gives, as a required field,
 * no more and no fewer, and each answer gives the engine's own, unchanged:
 * the workbook's or document's counts, each sheet's, and a merge preview's
 * stats. A page then shows them as they are and adds nothing up.
 */
import { readFileSync } from 'node:fs';
import JSZip from 'jszip';
import { afterAll, beforeAll, describe, expect, it } from 'vitest';
import type { z } from 'zod';
import { docxEngine, xlsxEngine, type DocDiff, type WorkbookDiff } from '../../src/engine';
import {
  DocCounts,
  DocxMergeStats,
  SheetCounts,
  WorkbookCounts,
  XlsxMergeStats,
} from '../../src/shared/api/engine';
import type { EvidencePack } from '../../src/shared/api/evidence';
import { makeXlsx, must } from '../helpers';
import {
  addPeople,
  ApiClient,
  openTestServices,
  startTestServer,
  type TestServer,
  type TestServices,
  PATIENT_TEST_MS,
} from './harness';

let services: TestServices;
let server: TestServer;
let ana: ApiClient;
let workspaceId: number;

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
  addPeople(services, [['vp', 'Vera', 'VP']]);
  ana = new ApiClient(server);
  await ana.call('POST', '/auth/sign-in', {
    json: { email: 'ana@example.com', password: 'a long password' },
  });
  workspaceId = services.wf.createWorkspace('Counted', '', {
    members: { ana: 'owner', vp: 'owner' },
  }).id;
}, PATIENT_TEST_MS);

afterAll(async () => {
  await server.close();
  await services.close();
}, PATIENT_TEST_MS);

/** A package with parts rewritten, each edit required to change its part. */
async function edited(
  file: Buffer,
  edits: Record<string, (xml: string) => string>,
): Promise<Buffer> {
  const zip = await JSZip.loadAsync(file);
  for (const [part, edit] of Object.entries(edits)) {
    const xml = await zip.file(part)?.async('string');
    if (xml === undefined) throw new Error(`no ${part}`);
    const changed = edit(xml);
    if (changed === xml) throw new Error(`the edit to ${part} changed nothing`);
    zip.file(part, changed);
  }
  return zip.generateAsync({ type: 'nodebuffer' });
}

/** The same package, its parts written again: other bytes, the same content. */
async function rezipped(file: Buffer): Promise<Buffer> {
  const zip = await JSZip.loadAsync(file);
  return zip.generateAsync({ type: 'nodebuffer', compression: 'DEFLATE' });
}

const WORD = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';

/** A document whose body holds `body`. */
function doc(body: string): Promise<Buffer> {
  const zip = new JSZip();
  zip.file(
    '[Content_Types].xml',
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/></Types>',
  );
  zip.file(
    '_rels/.rels',
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/></Relationships>',
  );
  zip.file(
    'word/document.xml',
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:document xmlns:w="${WORD}"><w:body>${body}</w:body></w:document>`,
  );
  return zip.generateAsync({ type: 'nodebuffer' });
}
const para = (text: string, runProps = ''): string =>
  `<w:p><w:r>${runProps ? `<w:rPr>${runProps}</w:rPr>` : ''}<w:t>${text}</w:t></w:r></w:p>`;

/** Lists the engine's lists hold besides sheets and blocks: every array but these. */
const NOT_ITEMS = new Set(['sheets', 'blocks', 'notices', 'notRecalculated', 'alsoDifferent']);

/** Every entry a comparison lists, counted here from the lists alone. */
function listed(diff: WorkbookDiff | DocDiff): number {
  let n = diff.alsoDifferent?.length ?? 0;
  for (const [key, value] of Object.entries(diff))
    if (!NOT_ITEMS.has(key) && Array.isArray(value)) n += value.length;
  if ('sheets' in diff) {
    for (const sheet of diff.sheets) {
      if (sheet.status === 'added' || sheet.status === 'removed' || sheet.status === 'renamed') n++;
      // recalculated values too: the summary names them ("3 recalculated")
      n += sheet.changes.length;
      n += sheet.structural.length;
    }
    return n;
  }
  // a move is one change, listed at its new place
  return (
    n + diff.blocks.filter((b) => b.status !== 'same' && !(b.move && b.status === 'deleted')).length
  );
}

interface Pair {
  name: string;
  kind: 'xlsx' | 'docx';
  base: () => Promise<Buffer>;
  head: (base: Buffer) => Promise<Buffer>;
  /** what the comparison must at least list, so the pair is the case it names */
  expect: (diff: WorkbookDiff & DocDiff) => void;
}

const FIXTURES = 'tests/web/fixtures/self-check-fails';

const PAIRS: Pair[] = [
  {
    // the files change as the engine learns to merge them; the case is the column they insert
    name: 'the review’s inserted column (the self-check-fails files)',
    kind: 'xlsx',
    base: async () => readFileSync(`${FIXTURES}/1-starting-point.xlsx`),
    head: async () => readFileSync(`${FIXTURES}/3-draft-column-inserted.xlsx`),
    expect: (d) => expect(d.counts.colsInserted).toBe(1),
  },
  {
    name: 'a table grown by a column',
    kind: 'xlsx',
    base: async () => readFileSync(`${FIXTURES}/1-starting-point.xlsx`),
    head: (base) =>
      edited(base, {
        'xl/tables/table1.xml': (xml) =>
          xml
            .replace('ref="A1:B5"', 'ref="A1:C5"')
            .replace('<autoFilter ref="A1:B4"/>', '<autoFilter ref="A1:C4"/>')
            .replace('<tableColumns count="2">', '<tableColumns count="3">')
            .replace('</tableColumns>', '<tableColumn id="3" name="Tax"/></tableColumns>'),
        'xl/worksheets/sheet1.xml': (xml) =>
          xml.replace('<c r="E1"', '<c r="C1" t="inlineStr"><is><t>Tax</t></is></c><c r="E1"'),
      }),
    expect: (d) => expect(d.tables?.length).toBe(1),
  },
  {
    name: 'a sheet renamed',
    kind: 'xlsx',
    base: () => makeXlsx({ Data: [[1, 2]] }),
    head: (base) =>
      edited(base, { 'xl/workbook.xml': (xml) => xml.replace('name="Data"', 'name="Figures"') }),
    expect: (d) => expect(d.counts.sheetsRenamed).toBe(1),
  },
  {
    name: 'a sheet added',
    kind: 'xlsx',
    base: () => makeXlsx({ Data: [[1, 2]] }),
    head: () => makeXlsx({ Data: [[1, 2]], More: [[3]] }),
    expect: (d) => expect(d.counts.sheetsAdded).toBe(1),
  },
  {
    name: 'a column width changed',
    kind: 'xlsx',
    base: () => makeXlsx({ Data: [[1, 2]] }),
    head: (base) =>
      edited(base, {
        'xl/worksheets/sheet1.xml': (xml) =>
          xml.replace(
            '<sheetData',
            '<cols><col min="1" max="1" width="30" customWidth="1"/></cols><sheetData',
          ),
      }),
    expect: (d) => expect(d.alsoDifferent?.length).toBeGreaterThan(0),
  },
  {
    name: 'a value typed',
    kind: 'xlsx',
    base: () => makeXlsx({ Data: [[1, 2]] }),
    head: () => makeXlsx({ Data: [[1, 3]] }),
    expect: (d) => expect(d.counts.input).toBe(1),
  },
  {
    name: 'a value typed that formulas follow (recalculated values count)',
    kind: 'xlsx',
    base: () => makeXlsx({ Data: [[1, '=A1*2', '=B1+1']] }),
    head: () => makeXlsx({ Data: [[5, '=A1*2', '=B1+1']] }),
    expect: (d) => expect(d.counts.recalc).toBe(2),
  },
  {
    name: 'a cell’s number format changed (formatting is listed, not only counted)',
    kind: 'xlsx',
    base: () => makeXlsx({ Data: [[1, 0.5]] }),
    head: () => makeXlsx({ Data: [[1, 0.5]] }, { 'Data!B1': '0.0%' }),
    expect: (d) => expect(d.counts.format).toBe(1),
  },
  {
    name: 'a row added at the end',
    kind: 'xlsx',
    base: () => makeXlsx({ Data: [[1, 2]] }),
    head: () =>
      makeXlsx({
        Data: [
          [1, 2],
          [3, 4],
        ],
      }),
    expect: (d) => expect(d.counts.rowsAdded).toBe(1),
  },
  {
    name: 'a workbook written again, nothing changed',
    kind: 'xlsx',
    base: () => makeXlsx({ Data: [[1, 2]] }),
    head: (base) => rezipped(base),
    expect: (d) => expect(d.summary).toBe('No changes'),
  },
  {
    name: 'a document with only formatting changed',
    kind: 'docx',
    base: () => doc(para('Hello') + para('World')),
    head: () => doc(para('Hello', '<w:b/>') + para('World')),
    expect: (d) =>
      expect(d.blocks.some((b) => b.status !== 'same') || !!d.alsoDifferent).toBe(true),
  },
  {
    name: 'an empty paragraph added',
    kind: 'docx',
    base: () => doc(para('Hello') + para('World')),
    head: () => doc(`${para('Hello')}<w:p/>${para('World')}`),
    expect: (d) => expect(d.counts.inserted).toBe(1),
  },
  {
    name: 'a document written again, nothing changed',
    kind: 'docx',
    base: () => doc(para('Hello') + para('World')),
    head: (base) => rezipped(base),
    expect: (d) => expect(d.summary).toBe('No changes'),
  },
];

/**
 * The evidence pack's numbers are the entries it lists (the review: "2 cells
 * changed: 2 formatting" above an empty table), and each entry is the
 * engine's whole (the review: a row added at the end recorded as inserted).
 */
function packListsWhatItCounts(
  pack: EvidencePack['whatChanged'],
  mine: WorkbookDiff | DocDiff,
): void {
  const also = pack.alsoDifferent ?? [];
  if ('sheets' in mine) {
    const cells = pack.cells ?? [];
    const structural = pack.structural ?? [];
    expect(pack.changes, 'every entry, counted').toBe(
      cells.length + structural.length + pack.items.length + also.length,
    );
    const ofType = (type: string) => cells.filter((c) => c.type === type).length;
    const { counts } = mine;
    expect(pack.recalculatedCells, 'recalculated, counted').toBe(ofType('value recalculated'));
    expect(ofType('value recalculated'), 'recalculated, listed').toBe(counts.recalc);
    expect(ofType('formatting changed'), 'formatting, listed').toBe(counts.format);
    expect(ofType('input changed'), 'typed values, listed').toBe(counts.input);
    expect(ofType('formula changed') + ofType('formula replaced by a typed value')).toBe(
      counts.formula,
    );
    expect(ofType('formula replaced by a typed value')).toBe(counts.hardcoded);
    // each engine item, whole: cells by type and place, lines as the engine gave them
    const engineCells = mine.sheets.flatMap((sh) =>
      sh.changes.map((c) => ({ sheet: sh.newName ?? sh.oldName ?? '', c })),
    );
    expect(cells.length, 'one entry per cell change').toBe(engineCells.length);
    engineCells.forEach(({ sheet, c }, i) => {
      const entry = cells[i];
      expect(entry, `cell ${i}`).toMatchObject({ sheet, cell: c.newAddr });
      expect(entry.formatToo ?? false, `cell ${i}: formatting too`).toBe(c.formatToo ?? false);
      expect(entry.before.numberFormat ?? null).toBe(c.before?.numFmt ?? null);
      expect(entry.after.numberFormat ?? null).toBe(c.after?.numFmt ?? null);
    });
    const engineLines = mine.sheets.flatMap((sh) =>
      sh.structural.map((st) => ({ ...st, sheet: sh.newName ?? sh.oldName ?? '' })),
    );
    expect(
      structural.filter((st) => !st.kind.startsWith('sheet-')),
      'lines, as the engine gave them',
    ).toEqual(engineLines);
  } else {
    const paragraphs = pack.paragraphs ?? [];
    expect(pack.changes, 'every entry, counted').toBe(
      paragraphs.length + pack.items.length + also.length,
    );
    const shown = mine.blocks.filter(
      (b) => b.status !== 'same' && !(b.move && b.status === 'deleted'),
    );
    expect(paragraphs.length).toBe(shown.length);
    shown.forEach((b, i) => {
      expect(paragraphs[i].formatChanged ?? false, `paragraph ${i}: formatting`).toBe(
        b.formatChanged ?? false,
      );
      expect(paragraphs[i].styleChanged ?? false, `paragraph ${i}: style`).toBe(
        b.styleChanged ?? false,
      );
    });
  }
  // the other lists' entries, whole (`sheet` is null where the engine gives none)
  const engineItems = Object.entries(mine)
    .filter(([key, value]) => !NOT_ITEMS.has(key) && Array.isArray(value))
    .flatMap(([, value]) => value as Array<Record<string, unknown>>);
  expect(
    pack.items.map((entry) => (entry.sheet === null ? { ...entry, sheet: undefined } : entry)),
    'items, as the engine gave them',
  ).toEqual(engineItems);
}

/** The `changes` of counts an answer gives. */
function changesOf(counts: unknown, where: string): number {
  const n = (counts as { changes?: unknown } | null)?.changes;
  if (typeof n !== 'number')
    throw new Error(`${where}: no number of changes in ${JSON.stringify(counts)}`);
  return n;
}

/** The engine's own comparison of two files, worked out here. */
async function engineDiff(
  kind: Pair['kind'],
  a: Buffer,
  b: Buffer,
): Promise<WorkbookDiff | DocDiff> {
  if (kind === 'xlsx') return xlsxEngine.diff(await xlsxEngine.parse(a), await xlsxEngine.parse(b));
  return docxEngine.diff(await docxEngine.parse(a), await docxEngine.parse(b));
}

/** The engine's own merge stats for three files, worked out here. */
async function engineStats(
  kind: Pair['kind'],
  base: Buffer,
  main: Buffer,
  head: Buffer,
): Promise<Record<string, number>> {
  if (kind === 'xlsx') {
    const [b, m, h] = await Promise.all([base, main, head].map((f) => xlsxEngine.parse(f)));
    return xlsxEngine.merge(b, m, h, {}).stats;
  }
  const [b, m, h] = await Promise.all([base, main, head].map((f) => docxEngine.parse(f)));
  return docxEngine.merge(b, m, h, {}).stats;
}

/** The counts a contract declares and the engine may leave out. */
function optionalIn(declared: z.ZodObject): string[] {
  return Object.keys(declared.shape).filter(
    (field) => declared.shape[field]?.safeParse(undefined).success,
  );
}

/**
 * Counts an answer gives: the engine gives every field the contract requires, and no field it
 * does not declare (one it declares optional, such as the records moved, only when there are
 * some); the answer has each, as a number; and each is the engine's own.
 */
function sameCounts(declared: z.ZodObject, given: unknown, engine: object, where: string): void {
  const fields = Object.keys(declared.shape);
  const optional = new Set(optionalIn(declared));
  const engineGives = Object.keys(engine);
  expect(
    engineGives.filter((field) => !optional.has(field)).toSorted(),
    `${where}: what the contract requires`,
  ).toEqual(fields.filter((field) => !optional.has(field)).toSorted());
  expect(
    engineGives.filter((field) => !fields.includes(field)),
    `${where}: what the contract does not declare`,
  ).toEqual([]);
  expect(declared.safeParse(given).error?.issues ?? [], `${where}: required`).toEqual([]);
  expect(given, `${where}: the engine's numbers`).toEqual(engine);
}

/** What these answers hold that is looked at here. */
interface Answer {
  counts?: unknown;
  stats?: unknown;
  mainMoved?: boolean;
  items?: Array<{ id?: number; diff?: { counts: unknown }; changes?: { counts: unknown } | null }>;
  whatChanged?: EvidencePack['whatChanged'];
}

async function get(url: string): Promise<Answer> {
  const reply = await ana.call('GET', url);
  expect(reply.status, `${url}: ${JSON.stringify(reply.json)}`).toBe(200);
  return reply.json as Answer;
}

describe('the counts a comparison may leave out', () => {
  it('are the records moved alone: every other count is always given', () => {
    expect(optionalIn(SheetCounts)).toEqual(['rowsMoved', 'rowsMovedEdited']);
    expect(optionalIn(WorkbookCounts)).toEqual(['rowsMoved', 'rowsMovedEdited']);
    expect(optionalIn(DocCounts)).toEqual([]);
  });
});

describe('the number of changes is what the comparison lists', () => {
  it.each(PAIRS)('$name', async (pair) => {
    const { wf } = services;
    const base = await pair.base();
    const head = await pair.head(base);
    const file = await wf.addFile(workspaceId, `${pair.name}.${pair.kind}`, base, 'ana');
    const draft = wf.startDraft(file.id, pair.name, 'ana');
    await wf.addDraftVersion(draft.id, head, 'head', 'ana', 'upload');
    const { baseVersionId, headVersionId } = wf.draft(draft.id);

    // the whole comparison, as the API gives it
    const diff = (await get(
      `/versions/${baseVersionId}/compare/${headVersionId}`,
    )) as WorkbookDiff & DocDiff;
    pair.expect(diff);
    const want = listed(diff);
    expect(want === 0, `“${diff.summary}”`).toBe(diff.summary === 'No changes');

    // every count, the engine's own: the whole comparison's and each sheet's
    const mine = await engineDiff(pair.kind, base, head);
    const Counts = pair.kind === 'xlsx' ? WorkbookCounts : DocCounts;
    sameCounts(Counts, diff.counts, mine.counts, 'comparison');
    if ('sheets' in mine) {
      expect(diff.sheets.map((s) => s.newName ?? s.oldName)).toEqual(
        mine.sheets.map((s) => s.newName ?? s.oldName),
      );
      mine.sheets.forEach((sheet, i) =>
        sameCounts(SheetCounts, diff.sheets[i].counts, sheet.counts, `sheet ${i + 1}`),
      );
    }

    // the draft, then the change request's page
    const draftCounts = (await get(`/drafts/${draft.id}`)).counts;
    expect(changesOf(draftCounts, 'draft')).toBe(want);
    sameCounts(Counts, draftCounts, mine.counts, 'draft');
    const cr = await wf.openChangeRequest(draft.id, pair.name, '', ['vp'], 'ana');
    const pageCounts = (await get(`/change-requests/${cr.id}`)).counts;
    expect(changesOf(pageCounts, 'page')).toBe(want);
    sameCounts(Counts, pageCounts, mine.counts, 'page');

    // the list of requests (stored after the first comparison; a list never waits)
    const list = await get(`/workspaces/${workspaceId}/change-requests?limit=100`);
    const row = list.items?.find((r) => r.id === cr.id);
    expect(changesOf(row?.diff?.counts, 'list')).toBe(want);
    sameCounts(Counts, row?.diff?.counts, mine.counts, 'list');

    // a merge preview while Main has not moved: merging is a copy, and nothing was combined
    const copy = await ana.call('POST', `/change-requests/${cr.id}/merge-preview`, {
      json: { resolutions: {} },
    });
    expect(copy.status, JSON.stringify(copy.json)).toBe(200);
    expect(copy.json as Answer).toMatchObject({ mainMoved: false, stats: null, notCarried: [] });

    // merged (Main had not moved: the merged file is the draft's, byte for byte)
    wf.review(cr.id, 'approved', '', 'vp', headVersionId);
    await wf.merge(cr.id, {}, 'vp');
    // Main's versions, each against the one before
    const versions = await get(`/files/${file.id}/versions`);
    const newest = versions.items?.[0];
    expect(changesOf(newest?.changes?.counts, 'versions')).toBe(want);
    sameCounts(Counts, newest?.changes?.counts, mine.counts, 'versions');

    // the evidence pack: what it says changed, counted the same, and listed whole
    const pack = must((await get(`/change-requests/${cr.id}/evidence`)).whatChanged, 'pack');
    expect(pack.changes, 'evidence').toBe(want);
    expect(pack.alsoDifferent ?? [], 'evidence: also different').toEqual(diff.alsoDifferent ?? []);
    const items = Object.entries(diff)
      .filter(([key, value]) => !NOT_ITEMS.has(key) && Array.isArray(value))
      .reduce((n, [, value]) => n + (value as unknown[]).length, 0);
    expect(pack.items.length, 'evidence items').toBe(items);
    packListsWhatItCounts(pack, mine);

    // a merge preview once Main has moved (to the starting point written again): the engine's stats
    const other = await wf.addFile(workspaceId, `${pair.name}, merged.${pair.kind}`, base, 'ana');
    const real = wf.startDraft(other.id, pair.name, 'ana');
    await wf.addDraftVersion(real.id, head, 'head', 'ana', 'upload');
    const again = await rezipped(base);
    const mover = wf.startDraft(other.id, 'Main moves', 'ana');
    await wf.addDraftVersion(mover.id, again, 'again', 'ana', 'upload');
    const moverCr = await wf.openChangeRequest(mover.id, 'Main moves', '', ['vp'], 'ana');
    wf.review(moverCr.id, 'approved', '', 'vp', wf.draft(mover.id).headVersionId);
    await wf.merge(moverCr.id, {}, 'vp');
    const realCr = await wf.openChangeRequest(real.id, pair.name, '', ['vp'], 'ana');
    const preview = await ana.call('POST', `/change-requests/${realCr.id}/merge-preview`, {
      json: { resolutions: {} },
    });
    expect(preview.status, JSON.stringify(preview.json)).toBe(200);
    const merged = preview.json as Answer;
    expect(merged.mainMoved).toBe(true);
    expect(Array.isArray((preview.json as { notCarried: unknown }).notCarried)).toBe(true);
    const Stats = pair.kind === 'xlsx' ? XlsxMergeStats : DocxMergeStats;
    sameCounts(
      Stats,
      merged.stats,
      await engineStats(pair.kind, base, again, head),
      'merge preview',
    );
  });
});
