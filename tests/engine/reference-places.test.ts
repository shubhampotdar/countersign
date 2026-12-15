/**
 * Guard H of the sixth review: the list of places that hold a reference
 * (REFERENCE_PLACES, shift-refs.ts) is executable. Each place has a fixture
 * (builders/reference-places.ts) that plants a reference to sheet S1 and
 * checks where it is after each of five edits:
 *
 * - a row inserted and a row deleted, by a row edit (the patch writer);
 * - a column inserted and a column deleted, and the sheet renamed, by the
 *   draft of a merge whose Main changed a value on the same sheet.
 *
 * After a row edit, and after a rename (the patch writer renames a sheet in
 * place, round 11), every reference must be where the edit puts it. Column
 * edits go to the rebuild writer, which keeps only what ExcelJS
 * models: there each place is in one of two columns of the table below
 * (NOT_MOVED): moved to where the edit puts it, or dropped with the write
 * naming it in `lost` (LOSS says by which words). None is left where it was
 * without a word, and no write is one Excel would repair. The reference scan
 * reads its known places from the same list (ref-scan.ts).
 */
import JSZip from 'jszip';
import { describe, expect, it } from 'vitest';
import { xlsxEngine } from '../../src/engine/xlsx/engine';
import { parseXlsx } from '../../src/engine/xlsx/parse';
import { REFERENCE_PLACES } from '../../src/engine/xlsx/shift-refs';
import { validatePackage } from '../../src/engine/common/validate';
import { NOTE_BOXES, applyEditsDetailed } from '../../src/engine/xlsx/write';
import {
  BASE,
  GROUPS,
  PLANTED,
  layout,
  placeValues,
  placesBook,
  type Group,
  type Layout,
} from './builders/reference-places';

interface Edit {
  name: string;
  /** the places that are not moved, each named in `lost`; every other place must move */
  notMoved: readonly string[];
  after: Layout;
  run: (group: Group) => Promise<{ buffer: Buffer; named: string[]; inputs: Buffer[] }>;
}

async function rowEdit(group: Group, kind: 'insertRow' | 'deleteRow', row: number) {
  const out = await applyEditsDetailed(placesBook(BASE, [group]), [{ kind, sheet: 'S1', row }]);
  return { buffer: out.buffer, named: out.lost ?? [], inputs: [placesBook(BASE, [group])] };
}

async function draftEdit(group: Group, after: Layout) {
  const base = placesBook(BASE, [group]);
  const main = placesBook(BASE, [group], true);
  const draft = placesBook(after, [group]);
  const [b, m, d] = await Promise.all([parseXlsx(base), parseXlsx(main), parseXlsx(draft)]);
  const result = xlsxEngine.merge(b, m, d, {});
  expect(result.unresolved).toEqual([]);
  const out = await result.write({ base, main, branch: draft });
  // the rebuild's reason says why the file was rebuilt, not what it lost: only `lost` names
  return { buffer: out.buffer, named: out.lost ?? [], inputs: [base, main, draft] };
}

/** The words in `lost` that name a place the rebuild dropped. */
const LOSS: Record<string, string> = {
  'worksheet hyperlink ref': 'hyperlink',
  'worksheet hyperlink location': 'hyperlink',
  'worksheet autoFilter ref': 'sheet filter',
  'worksheet sortState ref': 'sort order',
  'worksheet sortCondition ref': 'sort order',
  'worksheet protectedRange sqref': 'protected range',
  'worksheet ignoredError sqref': 'ignored error check',
  'worksheet cellWatch r': 'watched cell',
  'worksheet scenarios sqref': 'what-if scenario',
  'worksheet inputCells r': 'what-if scenario',
  'worksheet dataRef ref': 'data consolidation setting',
  'worksheet f #': 'sparkline',
  'worksheet sqref #': 'sparkline',
  'worksheet brk id': 'page break',
  'table table ref': 'Excel table',
  'table autoFilter ref': 'Excel table',
  'table sortState ref': 'Excel table',
  'table sortCondition ref': 'Excel table',
  'table calculatedColumnFormula #': 'Excel table',
  'table totalsRowFormula #': 'Excel table',
  'pivotTable location ref': 'pivot table',
  'pivotCache worksheetSource ref': 'pivot cache',
  'chart f #': 'chart',
  'drawing row #': 'drawing',
  'drawing col #': 'drawing',
  'threadedComments threadedComment ref': 'comment part',
  'ctrlProp formControlPr fmlaLink': 'controlproperties',
  'ctrlProp formControlPr fmlaRange': 'controlproperties',
  'ctrlProp formControlPr fmlaGroup': 'controlproperties',
  'ctrlProp formControlPr fmlaTxbx': 'controlproperties',
  'vml FmlaLink #': 'form control drawing',
  'vml FmlaRange #': 'form control drawing',
  'vml FmlaGroup #': 'form control drawing',
  'vml FmlaTxbx #': 'form control drawing',
  'worksheet row #': 'form control',
  'worksheet col #': 'form control',
  'vml Anchor #': 'form control drawing',
};

/** What the rebuild drops on any sheet: the parts and sheet items ExcelJS does not model. */
const REBUILD_DROPS = [
  'worksheet hyperlink ref',
  'worksheet hyperlink location',
  'worksheet sortState ref',
  'worksheet sortCondition ref',
  'worksheet protectedRange sqref',
  'worksheet ignoredError sqref',
  'worksheet cellWatch r',
  'worksheet scenarios sqref',
  'worksheet inputCells r',
  'worksheet dataRef ref',
  'worksheet f #',
  'worksheet sqref #',
  'worksheet brk id',
  'pivotTable location ref',
  'pivotCache worksheetSource ref',
  'chart f #',
  'drawing row #',
  'drawing col #',
  'threadedComments threadedComment ref',
  'ctrlProp formControlPr fmlaLink',
  'ctrlProp formControlPr fmlaRange',
  'ctrlProp formControlPr fmlaGroup',
  'ctrlProp formControlPr fmlaTxbx',
  'vml FmlaLink #',
  'vml FmlaRange #',
  'vml FmlaGroup #',
  'vml FmlaTxbx #',
  'worksheet row #',
  'worksheet col #',
  'vml Anchor #',
];

/** An Excel table: kept, its references moved, on a rename; dropped on a column edit. */
const TABLE_PLACES = REFERENCE_PLACES.filter((place) => place.startsWith('table '));

/** The table of guard H for the rebuild writer: per edit, the places not moved (a rename moves all). */
const NOT_MOVED = {
  columns: [...REBUILD_DROPS, 'worksheet autoFilter ref', ...TABLE_PLACES],
};

const ROW_INSERTED = layout('S1', [3], [], [], []);
const ROW_DELETED = layout('S1', [], [3], [], []);
const COLUMN_INSERTED = layout('S1', [], [], [2], []);
const COLUMN_DELETED = layout('S1', [], [], [], [1]);
const RENAMED = layout('Data', [], [], [], []);

const EDITS: Edit[] = [
  {
    name: 'a row inserted',
    notMoved: [],
    after: ROW_INSERTED,
    run: (g) => rowEdit(g, 'insertRow', 3),
  },
  {
    name: 'a row deleted',
    notMoved: [],
    after: ROW_DELETED,
    run: (g) => rowEdit(g, 'deleteRow', 3),
  },
  {
    name: 'a column inserted',
    notMoved: NOT_MOVED.columns,
    after: COLUMN_INSERTED,
    run: (g) => draftEdit(g, COLUMN_INSERTED),
  },
  {
    name: 'a column deleted',
    notMoved: NOT_MOVED.columns,
    after: COLUMN_DELETED,
    run: (g) => draftEdit(g, COLUMN_DELETED),
  },
  {
    name: 'the sheet renamed',
    notMoved: [],
    after: RENAMED,
    run: (g) => draftEdit(g, RENAMED),
  },
];

/** Attributes read beside a place: the sheet a range is on follows a rename. */
const ALSO: Record<string, string[]> = {
  'worksheet dataRef ref': ['dataRef sheet'],
  'pivotCache worksheetSource ref': ['worksheetSource sheet'],
};

const folderOf = (name: string): string => name.slice(0, name.lastIndexOf('/') + 1);

/**
 * The planted parts as the file has them. A rebuild names its parts its own
 * way: the first sheet's part is found through the workbook, and any other
 * part by its folder (the fixture has one part in each).
 */
async function texts(buffer: Buffer, parts: string[]): Promise<Map<string, string>> {
  const zip = await JSZip.loadAsync(buffer);
  const read = async (name: string): Promise<string> =>
    (await zip.file(name)?.async('string')) ?? '';
  const book = await read('xl/workbook.xml');
  const firstId = /<(?:\w+:)?sheet\b[^>]*\br:id="([^"]+)"/.exec(book)?.[1] ?? '';
  const rels = await read('xl/_rels/workbook.xml.rels');
  const target = new RegExp(`<Relationship\\b[^>]*\\bId="${firstId}"[^>]*\\bTarget="([^"]+)"`).exec(
    rels,
  )?.[1];
  const firstSheet = target && `xl/${target.replace(/^\/?xl\//, '')}`;
  const out = new Map<string, string>();
  for (const part of parts) {
    if (part === 'xl/worksheets/sheet1.xml') {
      out.set(part, firstSheet ? await read(firstSheet) : '');
      continue;
    }
    const found = Object.keys(zip.files).filter(
      (name) => folderOf(name) === folderOf(part) && !name.endsWith('/'),
    );
    out.set(part, (await Promise.all(found.map(read))).join(''));
  }
  return out;
}

/** A place's values across parts, sorted. */
const read = (map: Map<string, string>, element: string, attribute: string): string[] =>
  [...map.values()].flatMap((xml) => placeValues(xml, element, attribute)).toSorted();

/** Each planted place whose values are not those of the file as it must read: the key, wanted and found. */
async function misplaced(group: Group, written: Buffer, after: Layout): Promise<string[]> {
  const { parts, places } = PLANTED[group];
  const [got, want] = await Promise.all([
    texts(written, parts),
    texts(placesBook(after, [group]), parts),
  ]);
  const out: string[] = [];
  for (const place of places) {
    const [, element, attribute] = place.split(' ');
    const checks: Array<[string, string]> = [
      [element, attribute],
      ...(ALSO[place] ?? []).map((also): [string, string] => also.split(' ') as [string, string]),
    ];
    for (const [el, attr] of checks) {
      const wanted = read(want, el, attr);
      const found = read(got, el, attr);
      if (JSON.stringify(wanted) !== JSON.stringify(found))
        out.push(`${place}: wanted ${wanted.join(' ')}, found ${found.join(' ')}`);
    }
  }
  return out;
}

describe('every place on the list has a fixture', () => {
  it('plants each place, and nothing the list does not hold', () => {
    const planted = GROUPS.flatMap((group) => PLANTED[group].places);
    expect(new Set(planted)).toEqual(new Set(REFERENCE_PLACES));
  });

  it('plants each place with a value the reader of the place finds', async () => {
    for (const group of GROUPS) {
      const parts = await texts(placesBook(BASE, [group]), PLANTED[group].parts);
      for (const place of PLANTED[group].places) {
        const [, element, attribute] = place.split(' ');
        const found = [...parts.values()].flatMap((xml) => placeValues(xml, element, attribute));
        expect(found.length, place).toBeGreaterThan(0);
      }
    }
  });
});

const problemKey = (problem: { where: string; message: string }): string =>
  `${problem.where} ${problem.message}`;

describe.each(EDITS)('$name', ({ after, run, notMoved }) => {
  it.each(GROUPS)(
    'moves the references in the %s parts, or names in lost each it dropped',
    async (group) => {
      const { buffer, named, inputs } = await run(group);
      const wrong = new Map(
        (await misplaced(group, buffer, after)).map((line) => [line.split(':')[0], line]),
      );
      const lost = named.join('\n').toLowerCase();
      for (const place of PLANTED[group].places) {
        const line = wrong.get(place);
        if (!notMoved.includes(place)) {
          expect(line, `${place} must move`).toBeUndefined();
          continue;
        }
        expect(line, `${place} is listed as not moved, but moved`).toBeDefined();
        // a note's box: ExcelJS draws it beside its cell, and the write says so
        const words = group === 'notes' && place === 'vml Anchor #' ? NOTE_BOXES : LOSS[place];
        expect(lost, `${place}: ${line ?? ''}`).toContain(words.toLowerCase());
        // dropped, not left where it was: a reference that stayed is a wrong one
        if (words !== NOTE_BOXES) expect(line, place).toMatch(/found\s*$/);
      }
      // and no write Excel would repair
      const before = new Set(
        inputs.flatMap((input) => validatePackage(input, { cells: true }).map(problemKey)),
      );
      const added = validatePackage(buffer, { cells: true }).filter(
        (p) => !before.has(problemKey(p)),
      );
      expect(added).toEqual([]);
    },
  );
});
