/**
 * Comparing two files costs what they hold, never its square: aligning rows,
 * columns and paragraphs, finding moved paragraphs, diffing words, matching
 * sheets, labelling changes, merging and redlining. Where the limits on a
 * file cannot bound the work (it depends on how two files differ), the
 * comparison spends a work budget and then simplifies, and says so in a
 * notice. Each input here took the old code tens of seconds or more; they are
 * scaled down so that a regression shows as a slow failure, not a stuck run.
 *
 * Time is measured in the bar (benchmarks/engine), alone, and not here, where
 * other test files share the machine: an input whose timed part takes a tenth
 * of its limit alone or more keeps only what is decided (the result, and the
 * notices saying the work stopped at its budget, or that it did not), and its
 * time is the bar case named beside it. Such an input is no larger than what
 * is decided needs: the redlines run at limits a tenth of the defaults (the
 * bar runs them at the defaults), and an untimed input past a work budget has
 * a third or more again the gaps the budget covers (the bar has the larger
 * input).
 */
import { describe, expect, it } from 'vitest';
import { DEFAULT_LIMITS, type Limits } from '../../src/engine/common/limits';
import { diffDocs, type DocDiff } from '../../src/engine/docx/diff';
import { docxEngine } from '../../src/engine/docx/engine';
import { mergeDocs } from '../../src/engine/docx/merge';
import { parseDocx, type DocModel } from '../../src/engine/docx/parse';
import { redlineDocx } from '../../src/engine/docx/redline';
import { diffWorkbooks } from '../../src/engine/xlsx/diff';
import { xlsxEngine } from '../../src/engine/xlsx/engine';
import {
  cellKey,
  type CellModel,
  type SheetModel,
  type WorkbookModel,
} from '../../src/engine/xlsx/types';
import { documentParts } from './builders/packages';
import { buildZip } from './builders/zip';
import { cpuMsSince, cpuStart } from './builders/cpu-time';

/**
 * Fast enough to mean "not the square of the paragraphs, rows, sheets or
 * cells", with room for a machine busy with other test files: each input
 * still timed here takes under a tenth of it alone (measured 11 December
 * 2026), and took the old code far longer.
 */
const QUICKLY_MS = 10_000;

function timed<T>(run: () => T): { value: T; ms: number } {
  const started = cpuStart();
  const value = run();
  return { value, ms: cpuMsSince(started) };
}

const paragraph = (text: string): string => `<w:p><w:r><w:t>${text}</w:t></w:r></w:p>`;
const SECTION = '<w:sectPr><w:pgSz w:w="11906" w:h="16838"/></w:sectPr>';

function documentOf(paragraphs: string[]): Buffer {
  return buildZip(documentParts(paragraphs.map(paragraph).join('') + SECTION));
}

const doc = (paragraphs: string[]): Promise<DocModel> => parseDocx(documentOf(paragraphs));

/** A document of `middle` between a first and a last paragraph. */
function between(middle: string): Buffer {
  return buildZip(documentParts(`${paragraph('first')}${middle}${paragraph('last')}${SECTION}`));
}

/**
 * The default limits with a tenth of the paragraphs and of the document's
 * nodes, the two a redline's input reaches: in the same proportion, so a
 * document at one limit is within the other and its redline is past the node
 * limit (not read back, still returned), as at the defaults.
 */
const TENTH: Limits = {
  ...DEFAULT_LIMITS,
  paragraphs: DEFAULT_LIMITS.paragraphs / 10,
  documentNodes: DEFAULT_LIMITS.documentNodes / 10,
};

/** A redline holds more elements than either version: read it with room for them. */
const readRedline = (file: Buffer): Promise<DocModel> =>
  parseDocx(file, { limits: { ...DEFAULT_LIMITS, documentNodes: 20_000_000 } });

/** `count` words of five characters, the same for every paragraph of a family. */
const family = (name: string, count: number): string =>
  Array.from({ length: count }, (_, i) => `${name}${String(i).padStart(3, '0')}`).join(' ');

const statuses = (diff: DocDiff): Record<string, number> => {
  const out: Record<string, number> = {};
  for (const block of diff.blocks) out[block.status] = (out[block.status] ?? 0) + 1;
  return out;
};

function sheetOf(name: string, cells: Array<[number, number, CellModel['value']]>): SheetModel {
  const sheet: SheetModel = { name, rowCount: 0, colCount: 0, cells: {} };
  for (const [r, c, value] of cells) {
    sheet.cells[cellKey(r, c)] = { r, c, value };
    sheet.rowCount = Math.max(sheet.rowCount, r);
    sheet.colCount = Math.max(sheet.colCount, c);
  }
  return sheet;
}

const book = (...sheets: SheetModel[]): WorkbookModel => ({ sheets });

/**
 * Rows of ten cells, one of them changed in every row but every 500th: each
 * gap of 499 changed rows takes a table of 499 x 499 row comparisons to pair.
 * The alignment budget covers 12 such gaps (measured 17 December 2026); these
 * are 20, so the last are paired by position.
 */
const GAP_ROWS = 10_000;

function rowGaps(changed: boolean): SheetModel {
  const width = 10;
  const cells: Array<[number, number, number]> = [];
  for (let r = 1; r <= GAP_ROWS; r++)
    for (let c = 1; c <= width; c++) {
      const change = changed && r % 500 !== 0 && c === (r % width) + 1;
      cells.push([r, c, r * width + c + (change ? 0.5 : 0)]);
    }
  return sheetOf('S', cells);
}

describe('finding moved paragraphs', () => {
  it('pairs a moved paragraph and a moved and reworded one', async () => {
    const intro = 'The tenant shall pay the rent on the first day of every month.';
    const notice =
      'Either party may end this lease with three months notice in writing to the other.';
    const reworded =
      'Either party may end this lease with two months notice in writing to the other.';
    const a = await doc(['Heading', intro, 'Middle paragraph that stays.', notice, 'Closing.']);
    const b = await doc([
      notice.replace('three', 'two'),
      'Heading',
      'Middle paragraph that stays.',
      'Closing.',
      intro,
    ]);
    const diff = diffDocs(a, b);
    expect(diff.counts.moved).toBe(2);
    expect(diff.counts.inserted).toBe(0);
    expect(diff.counts.deleted).toBe(0);
    const edited = diff.blocks.find((block) => block.status === 'inserted' && block.move?.edited);
    expect(edited?.segments).toEqual(
      expect.arrayContaining([
        { op: 'del', text: 'three' },
        { op: 'ins', text: 'two' },
      ]),
    );
    expect(b.blocks[edited?.newIndex ?? -1].text).toBe(reworded);
    expect(diff.notices).toBeUndefined();
  });

  it('finds every unchanged paragraph moved however many there are, by its text', async () => {
    const count = 20_000;
    const texts = Array.from(
      { length: count },
      (_, k) => `${k}a ${k}b ${k}c ${k}d ${k}e ${k}f ${k}g ${k}h`,
    );
    const [a, b] = await Promise.all([doc(texts), doc(texts.toReversed())]);
    const { value: diff, ms } = timed(() => diffDocs(a, b));
    expect(ms).toBeLessThan(QUICKLY_MS);
    // the reversed order leaves one paragraph in place; every other one moved
    expect(diff.counts.moved).toBe(count - 1);
    expect(diff.counts.inserted).toBe(0);
    expect(diff.counts.deleted).toBe(0);
    expect(diff.notices?.join(' ') ?? '').not.toMatch(/moved paragraphs/);
  });

  it('pairs a flood of alike deleted and inserted paragraphs within its budget (35 s at 4,000 before)', async () => {
    // two families of alike paragraphs, out of step: nothing lines up, and every
    // deleted paragraph is alike to half the inserted ones
    const count = 6_000;
    const x = family('xa', 25);
    const y = family('yb', 25);
    const body = (first: string, second: string, tag: string): string[] =>
      Array.from({ length: count }, (_, k) => `${k % 2 ? second : first} ${tag}${k}`);
    const [a, b] = await Promise.all([doc(body(x, y, 'a')), doc(body(y, x, 'b'))]);
    const { value: diff, ms } = timed(() => diffDocs(a, b));
    expect(ms).toBeLessThan(QUICKLY_MS);
    // each deleted paragraph starts with the inserted ones at its own place, and finds one there
    expect(diff.counts.moved).toBe(count);
  });

  it('stops comparing deleted and inserted paragraphs at its budget, shows the rest as deleted and inserted, and says so', async () => {
    // 20 of 200 words a paragraph, each alike (16 words shared) to one paragraph
    // of the other version only, at the mirrored place: no word is rare enough
    // to lead from one to the other, so finding each means comparing it with
    // hundreds of others
    const count = 6_000;
    let seed = 7;
    const random = (n: number): number => {
      seed = (seed * 1_103_515_245 + 12_345) % 2_147_483_648;
      return seed % n;
    };
    const vocabulary = Array.from({ length: 200 }, (_, i) => `v${String(i).padStart(3, '0')}`);
    const pairs = Array.from({ length: count }, () => {
      const words = [...vocabulary];
      for (let k = 0; k < 24; k++) {
        const pick = k + random(words.length - k);
        [words[k], words[pick]] = [words[pick], words[k]];
      }
      // the other version keeps 16 of the 20 words and takes 4 of the rest
      return {
        old: words.slice(0, 20).join(' '),
        new: [...words.slice(0, 16), ...words.slice(20, 24)].join(' '),
      };
    });
    const [a, b] = await Promise.all([
      doc(pairs.map((pair) => pair.old)),
      doc(pairs.map((pair) => pair.new).toReversed()),
    ]);
    const { value: diff, ms } = timed(() => diffDocs(a, b));
    expect(ms).toBeLessThan(QUICKLY_MS);
    expect(diff.notices).toContain(
      'Not every deleted paragraph was compared with every inserted one to find moved paragraphs, because there were too many to compare, so a moved paragraph may be shown as deleted in one place and inserted in another.',
    );
    // most are found; what was not is reported, as deleted and as inserted, whole
    expect(diff.counts.moved).toBeGreaterThan(count / 2);
    const unpaired = diff.blocks.filter(
      (block) => (block.status === 'deleted' || block.status === 'inserted') && !block.move,
    );
    expect(diff.counts.deleted).toBeGreaterThan(0);
    expect(unpaired.length).toBe(diff.counts.deleted + diff.counts.inserted);
    for (const block of unpaired)
      expect(block.segments).toEqual([
        {
          op: block.status === 'deleted' ? 'del' : 'ins',
          text:
            block.status === 'deleted'
              ? a.blocks[block.oldIndex ?? -1].text
              : b.blocks[block.newIndex ?? -1].text,
        },
      ]);
  });
});

describe('aligning paragraphs', () => {
  it('pairs the paragraphs of large gaps by position past its budget, and says so', async () => {
    // the same paragraph every 500, alike but different ones between: each gap
    // fills a table of 499 x 499 comparisons
    const count = 25_000;
    const x = family('xa', 22);
    const body = (tag: string): string[] =>
      Array.from({ length: count }, (_, k) =>
        k % 500 === 0 ? `anchor paragraph ${k}` : `${x} ${tag}${k}`,
      );
    const [a, b] = await Promise.all([doc(body('a')), doc(body('b'))]);
    const { value: diff, ms } = timed(() => diffDocs(a, b));
    expect(ms).toBeLessThan(QUICKLY_MS);
    expect(diff.notices).toContain(
      'Some paragraphs were matched by position rather than by wording, because comparing them all would take too long, so a change listed there may compare two paragraphs that do not belong together.',
    );
    // by position, each paragraph is still paired with its counterpart
    expect(statuses(diff)).toEqual({ same: count / 500, modified: count - count / 500 });
  });

  it('pairs runs of identical paragraphs between anchors without comparing them', async () => {
    const count = 60_000;
    const body = (tag: string): string[] =>
      Array.from({ length: count }, (_, k) => {
        if (k === 0 || k === count - 1) return `${tag} edge ${k}`;
        return k % 1000 === 0 ? `anchor ${k}` : 'the same paragraph';
      });
    const [a, b] = await Promise.all([doc(body('old')), doc(body('new'))]);
    const { value: diff, ms } = timed(() => diffDocs(a, b));
    expect(ms).toBeLessThan(QUICKLY_MS);
    expect(diff.notices).toBeUndefined();
    expect(diff.counts.modified).toBe(2);
    expect(statuses(diff)).toEqual({ same: count - 2, modified: 2 });
  });
});

describe('diffing the words of a paragraph', () => {
  it('shows a paragraph too costly to diff word by word as one replaced passage, and says so', async () => {
    const words = Array.from({ length: 30_000 }, (_, i) => i.toString(36));
    const before = `Start ${words.join(' ')} end.`;
    const after = `Start ${words.toReversed().join(' ')} end.`;
    const [a, b] = await Promise.all([
      doc(['anchor one', before, 'anchor two']),
      doc(['anchor one', after, 'anchor two']),
    ]);
    const { value: diff, ms } = timed(() => diffDocs(a, b));
    expect(ms).toBeLessThan(QUICKLY_MS);
    expect(diff.notices).toEqual([
      '1 changed paragraph is shown as one replaced passage rather than word by word, because comparing their words would take too long.',
    ]);
    const changed = diff.blocks.find((block) => block.status === 'modified');
    const ops = changed?.segments.map((segment) => segment.op);
    expect(ops).toEqual(['eq', 'del', 'ins', 'eq']);
    const text = (keep: 'del' | 'ins'): string =>
      (changed?.segments ?? [])
        .filter((segment) => segment.op === 'eq' || segment.op === keep)
        .map((segment) => segment.text)
        .join('');
    expect(text('del')).toBe(before);
    expect(text('ins')).toBe(after);
  });
});

describe('merging documents', () => {
  it('merges insertions both sides made at one place in time proportional to them', async () => {
    const count = 20_000;
    const inserted = (tag: string): string[] =>
      Array.from({ length: count }, (_, k) => `${tag} paragraph ${k}`);
    const shared = Array.from({ length: 100 }, (_, k) => `inserted by both ${k}`);
    const last = 'The one paragraph of the starting point.';
    const [base, main, branch] = await Promise.all([
      doc([last]),
      doc([...inserted('main'), ...shared, last]),
      doc([...inserted('draft'), ...shared, last]),
    ]);
    const { value: merged, ms } = timed(() => mergeDocs(base, main, branch));
    expect(ms).toBeLessThan(QUICKLY_MS);
    // Main's first, then the draft's; what both inserted appears once
    expect(merged.stats.inserted).toBe(2 * count + shared.length);
    const texts = merged.model.blocks.map((block) => block.text);
    expect(texts.slice(0, 2)).toEqual(['main paragraph 0', 'main paragraph 1']);
    expect(texts[count + shared.length]).toBe('draft paragraph 0');
    expect(texts.at(-1)).toBe(last);
    expect(texts.filter((text) => text === 'inserted by both 7')).toHaveLength(1);
    expect(merged.notices).toBeUndefined();
  });
});

describe('redlining a document', () => {
  // time: the bar's redlineDocx-reworded (the same at the default limit, near the text limit)
  it('redlines a document at the paragraph limit', async () => {
    const count = TENTH.paragraphs;
    const body = (changed: boolean): string[] =>
      Array.from(
        { length: count },
        (_, k) => `paragraph ${k} ${changed && k % 2 ? 'changed' : 'kept'}`,
      );
    const base = documentOf(body(false));
    const head = documentOf(body(true));
    const red = await redlineDocx(base, head, 'Test', new Date('2026-12-10T00:00:00Z'), {
      limits: TENTH,
    });
    // read with the changes accepted: the draft
    const accepted = await readRedline(red);
    expect(accepted.blocks).toHaveLength(count);
    expect(accepted.blocks.slice(0, 3).map((block) => block.text)).toEqual([
      'paragraph 0 kept',
      'paragraph 1 changed',
      'paragraph 2 kept',
    ]);
  });

  // time: the bar's redlineDocx-deleted-runs and redlineDocx-replaced-runs (the same at the
  // default node limit); here only the result
  it('redlines a paragraph of as many runs as the limits allow, deleted or replaced', async () => {
    // as many runs as the node limit allows: each is two elements and a run of text
    const runs = Math.floor(TENTH.documentNodes / 3) - 100;
    const long = `<w:p><w:pPr><w:jc w:val="center"/></w:pPr>${'<w:r><w:t>x</w:t></w:r>'.repeat(runs)}</w:p>`;
    const base = between(long);
    for (const [head, middle] of [
      [between(''), undefined],
      [between(long.replace('<w:t>x</w:t>', '<w:t>y</w:t>')), 'yx'],
    ] as const) {
      const red = await redlineDocx(base, head, 'Test', new Date('2026-12-10T00:00:00Z'), {
        limits: TENTH,
      });
      const accepted = (await readRedline(red)).blocks.map((block) => block.text);
      if (middle === undefined) expect(accepted).toEqual(['first', 'last']);
      else {
        expect(accepted).toHaveLength(3);
        expect(accepted[1].startsWith(middle)).toBe(true);
        expect(accepted[1]).toHaveLength(runs);
      }
    }
  });
});

describe('aligning rows and columns', () => {
  it('pairs the empty rows between sparse cells without comparing them (45 s before)', () => {
    const lastRow = 1_048_576;
    const sheet = (first: number, last: number): SheetModel => {
      const cells: Array<[number, number, number]> = [[1, 1, first]];
      for (let r = 500; r < lastRow; r += 500) cells.push([r, 1, r]);
      cells.push([lastRow, 1, last]);
      return sheetOf('S', cells);
    };
    const { value: diff, ms } = timed(() => diffWorkbooks(book(sheet(1, 3)), book(sheet(2, 4))));
    expect(ms).toBeLessThan(QUICKLY_MS);
    expect(diff.notices).toBeUndefined();
    expect(diff.sheets[0].changes.map((change) => change.newAddr)).toEqual(['A1', `A${lastRow}`]);
    expect(diff.sheets[0].structural).toEqual([]);
  });

  // time: the bar's diffWorkbooks-row-gaps (the same rows, 25,000 of them)
  it('pairs the rows of large gaps by position past its budget, and says so', () => {
    const diff = diffWorkbooks(book(rowGaps(false)), book(rowGaps(true)));
    expect(diff.notices).toEqual([
      'Some rows or columns of one sheet were matched by position rather than by content, because comparing them all would take too long, so a change listed there may compare two rows or columns that do not belong together.',
    ]);
    // by position, every row is paired with the row in its place
    expect(diff.sheets[0].structural).toEqual([]);
    expect(diff.counts.input).toBe(GAP_ROWS - GAP_ROWS / 500);
  });

  // time: the bar's diffWorkbooks-tall-sheets (as many cells as the limits allow)
  it('aligns many tall sheets within one budget for the whole workbook', () => {
    const sheets = 500;
    const rows = Math.floor(DEFAULT_LIMITS.rows / sheets);
    // as many cells as the cell limit allows, the same value in each but the ends
    const step = Math.ceil(rows / Math.floor(DEFAULT_LIMITS.cells / sheets));
    const workbook = (offset: number): WorkbookModel =>
      book(
        ...Array.from({ length: sheets }, (_, s) => {
          const cells: Array<[number, number, number]> = [[1, 1, 1 + offset]];
          for (let r = 1 + step; r < rows; r += step) cells.push([r, 1, 5]);
          cells.push([rows, 1, 2 + offset]);
          return sheetOf(`S${s + 1}`, cells);
        }),
      );
    const diff = diffWorkbooks(workbook(0), workbook(10));
    // within the budget: nothing was lined up by position
    expect(diff.notices).toBeUndefined();
    expect(diff.counts.input).toBe(2 * sheets);
    expect(diff.counts.rowsInserted + diff.counts.rowsDeleted).toBe(0);
  });
});

/** A thousand numbers ten to a row, each times `sign`. */
function values(sign: number): Array<[number, number, number]> {
  return Array.from({ length: 1000 }, (_, i) => [
    Math.floor(i / 10) + 1,
    (i % 10) + 1,
    sign * (i + 1),
  ]);
}

describe('matching sheets', () => {
  const sheets = 200;

  it('compares every unmatched sheet with every other once per sheet, not per pair (39 s before)', () => {
    const a = book(...Array.from({ length: sheets }, (_, i) => sheetOf(`Old ${i}`, values(1))));
    const b = book(...Array.from({ length: sheets }, (_, i) => sheetOf(`New ${i}`, values(-1))));
    const { value: diff, ms } = timed(() => diffWorkbooks(a, b));
    expect(ms).toBeLessThan(QUICKLY_MS);
    expect(diff.counts.sheetsAdded).toBe(sheets);
    expect(diff.counts.sheetsRemoved).toBe(sheets);
  });

  it('still finds renamed sheets by their content', () => {
    const a = book(...Array.from({ length: sheets }, (_, i) => sheetOf(`Old ${i}`, values(1))));
    const b = book(...Array.from({ length: sheets }, (_, i) => sheetOf(`New ${i}`, values(1))));
    const { value: diff, ms } = timed(() => diffWorkbooks(a, b));
    expect(ms).toBeLessThan(QUICKLY_MS);
    expect(diff.counts.sheetsRenamed).toBe(sheets);
    expect(diff.sheets.slice(0, 2).map((sheet) => [sheet.oldName, sheet.newName])).toEqual([
      ['Old 0', 'New 0'],
      ['Old 1', 'New 1'],
    ]);
  });
});

describe('labelling changes on a sheet reaching its far corner', () => {
  // time: the bar's diffWorkbooks-last-column (this input)
  it('labels changes in the last column from the cells, not the positions', () => {
    // labels in column A, a bold header in row 1 of the last column, cells down to the last row
    const changed = 20_000;
    const sheet = (offset: number): SheetModel => {
      const s = sheetOf('S', []);
      const add = (cell: CellModel): void => {
        s.cells[cellKey(cell.r, cell.c)] = cell;
        s.rowCount = Math.max(s.rowCount, cell.r);
        s.colCount = Math.max(s.colCount, cell.c);
      };
      add({ r: 1, c: 16_384, value: 'Total', styleKey: 'b' });
      for (let k = 0; k < changed; k++) {
        const r = 2 + k * 52;
        add({ r, c: 1, value: `Line ${k}` });
        add({ r, c: 16_384, value: k + offset });
      }
      add({ r: 1_048_576, c: 16_384, value: 'corner' });
      return s;
    };
    const diff = diffWorkbooks(book(sheet(0)), book(sheet(1)));
    expect(diff.counts.input).toBe(changed);
    expect(diff.sheets[0].changes[0]).toMatchObject({ newAddr: 'XFD2', label: 'Line 0 · Total' });
    expect(diff.sheets[0].changes.at(-1)?.label).toBe(`Line ${changed - 1} · Total`);
  });
});

describe('what a merge simplified reaches its result', () => {
  it('tells a workbook merge whose rows were lined up by position, naming the sheet', () => {
    // the input of 'pairs the rows of large gaps by position past its budget', as Main's change
    const merged = xlsxEngine.merge(
      book(rowGaps(false)),
      book(rowGaps(true)),
      book(rowGaps(false)),
      {},
    );
    expect(merged.notices).toContain(
      'Some rows or columns of “S” were lined up by position rather than by content, because comparing them all would take too long, so the merge may have paired rows or columns that do not belong together. Check that sheet in the merged file.',
    );
  });

  it('tells a document merge, and its written file, whose paragraphs were lined up by position', async () => {
    // the paragraphs of 'pairs the paragraphs of large gaps by position past its budget', as Main's
    // change, in 30 gaps rather than 50: the budget covers 22 (measured 17 December 2026)
    const count = 15_000;
    const x = family('xa', 22);
    const body = (tag: string): string[] =>
      Array.from({ length: count }, (_, k) =>
        k % 500 === 0 ? `anchor paragraph ${k}` : `${x} ${tag}${k}`,
      );
    const base = documentOf(body('a'));
    const main = documentOf(body('b'));
    const [baseModel, mainModel] = await Promise.all([parseDocx(base), parseDocx(main)]);
    const merged = docxEngine.merge(baseModel, mainModel, baseModel, {});
    const notice =
      'Some paragraphs were lined up by position rather than by wording, because comparing them all would take too long, so the merge may have paired paragraphs that do not belong together. Check the merged document.';
    expect(merged.notices).toEqual([notice]);
    expect((await merged.write({ base, main, branch: base })).notices).toEqual([notice]);
  });
});
