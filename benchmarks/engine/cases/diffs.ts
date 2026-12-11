/**
 * The costliest inputs found for comparing and merging, each made of files
 * the guard accepts at the default limits. A diff's cost is not bounded by
 * what a file holds alone: it depends on how two files differ (how many
 * paragraphs or rows fail to line up, how far apart they are). Where the
 * limits cannot bound the work, the diff spends a work budget and says in a
 * notice what it simplified; these cases are built to spend every budget.
 */
import { DEFAULT_LIMITS } from '../../../src/engine/common/limits';
import { diffDocs } from '../../../src/engine/docx/diff';
import { mergeDocs } from '../../../src/engine/docx/merge';
import { parseDocx, type DocModel } from '../../../src/engine/docx/parse';
import { redlineDocx } from '../../../src/engine/docx/redline';
import { diffWorkbooks } from '../../../src/engine/xlsx/diff';
import { parseXlsx } from '../../../src/engine/xlsx/parse';
import { cellKey, type SheetModel, type WorkbookModel } from '../../../src/engine/xlsx/types';
import { documentParts, type Part, workbookParts, worksheet, zip } from '../files';
import { operationCase, type OperationCases } from './types';

const L = DEFAULT_LIMITS;

/** Runs in one paragraph that the node limit allows: each is two elements and a run of text. */
const LONG_PARAGRAPH_RUNS = Math.floor(L.documentNodes / 3) - 100;

/** The last row and column a sheet can reach. */
const LAST_ROW = 1_048_576;
const LAST_COLUMN = 16_384;

/** A1-style column letters. */
function letters(col: number): string {
  let out = '';
  for (let c = col; c > 0; c = Math.floor((c - 1) / 26))
    out = String.fromCharCode(65 + ((c - 1) % 26)) + out;
  return out;
}

const numberCell = (ref: string, value: number): string => `<c r="${ref}"><v>${value}</v></c>`;

/** Rows of one cell each in column `col`, from `[row, value]` pairs in row order. */
function columnRows(col: number, cells: Iterable<[number, number]>): string {
  const rows: string[] = [];
  for (const [r, value] of cells)
    rows.push(`<row r="${r}">${numberCell(`${letters(col)}${r}`, value)}</row>`);
  return `<sheetData>${rows.join('')}</sheetData>`;
}

/** Rows of `width` cells each, the last ending in column `lastCol`: `[row, first value]` pairs in row order. */
function wideRows(lastCol: number, width: number, rows: Iterable<[number, number]>): string {
  const out: string[] = [];
  for (const [r, value] of rows) {
    const cells: string[] = [];
    for (let k = 0; k < width; k++)
      cells.push(numberCell(`${letters(lastCol - width + 1 + k)}${r}`, value + k));
    out.push(`<row r="${r}">${cells.join('')}</row>`);
  }
  return `<sheetData>${out.join('')}</sheetData>`;
}

/**
 * Cells a one-cell-per-row sheet can hold: each costs three XML elements
 * (row, cell, value), and the element limit counts them all, as the cell
 * limit counts the cells.
 */
const ONE_PER_ROW = Math.min(Math.floor((L.elements - 10_000) / 3), L.cells - 10);

/**
 * The diffWorkbooks-package case's sheet: ONE_PER_ROW rows of one number,
 * each row 20 points high; `shifted`, a row inserted at the top and the
 * middle row hidden.
 */
function packageSheet(shifted: boolean): string {
  const rows: string[] = shifted ? ['<row r="1"><c r="A1"><v>0</v></c></row>'] : [];
  for (let i = 1; i <= ONE_PER_ROW - 1; i++) {
    const r = shifted ? i + 1 : i;
    const hidden = shifted && i === Math.floor(ONE_PER_ROW / 2) ? ' hidden="1"' : '';
    rows.push(`<row r="${r}" ht="20" customHeight="1"${hidden}>${numberCell(`A${r}`, i)}</row>`);
  }
  return worksheet(`<sheetData>${rows.join('')}</sheetData>`);
}

/** A workbook whose sheets are named `prefix`1, `prefix`2, ... */
function workbook(sheets: string[], prefix = 'S'): Buffer {
  const parts = workbookParts(sheets).map((part): Part =>
    part.name === 'xl/workbook.xml'
      ? { name: part.name, content: String(part.content).replace(/name="S/g, `name="${prefix}`) }
      : part,
  );
  return zip(parts);
}

const document = (paragraphs: string[]): Buffer =>
  zip(documentParts(paragraphs.map((text) => `<w:p><w:r><w:t>${text}</w:t></w:r></w:p>`).join('')));

/** `count` words of five characters, the same for every paragraph of a family. */
const family = (name: string, count: number): string =>
  Array.from({ length: count }, (_, i) => `${name}${String(i).padStart(3, '0')}`).join(' ');

/**
 * Words per paragraph that keep 100,000 paragraphs under the text limit (a
 * paragraph's text is counted twice, for the paragraph and for its runs):
 * each word is six characters with its space, and two are left for the tag.
 * 18 at 24,000,000 characters (25 at 32,000,000).
 */
const WORDS_PER_PARAGRAPH = Math.floor(L.text / 2 / L.paragraphs / 6) - 2;

/**
 * Words of the word-level case's paragraphs: 1,900 of them, each word five
 * characters with its space, counted twice, under the text limit with room
 * for the anchors. 1,243 at 24,000,000 characters.
 */
const WORDS_PER_LONG_PARAGRAPH = Math.floor(L.text / 2 / 1_900 / 5) - 20;

async function docs(a: string[], b: string[]): Promise<[DocModel, DocModel]> {
  return Promise.all([parseDocx(document(a)), parseDocx(document(b))]);
}

async function workbooks(a: Buffer, b: Buffer): Promise<[WorkbookModel, WorkbookModel]> {
  return Promise.all([parseXlsx(a), parseXlsx(b)]);
}

/** A document's paragraphs: `first` and `second` alternating, each tagged with its place. */
function alternating(first: string, second: string, tag: string): string[] {
  return Array.from({ length: L.paragraphs }, (_, k) => `${k % 2 ? second : first} ${tag}${k}`);
}

/** 1,900 numbered anchor paragraphs, each followed by `text`. */
function anchored(text: string): string[] {
  return Array.from({ length: 1_900 }, (_, k) => [`anchor paragraph ${k}`, text]).flat();
}

/** One paragraph short of the limit, each different and tagged. */
function numbered(tag: string): string[] {
  return Array.from({ length: L.paragraphs - 1 }, (_, k) => `${tag} paragraph ${k}`);
}

/** A body of one paragraph of as many runs as the node limit allows, the first holding `first`. */
function longParagraph(first: string): string {
  return `<w:p><w:r><w:t>${first}</w:t></w:r>${'<w:r><w:t>x</w:t></w:r>'.repeat(LONG_PARAGRAPH_RUNS - 1)}</w:p><w:sectPr/>`;
}

/** A workbook of one sheet with a cell every 500 rows of column A, `first` and `last` at its ends. */
/**
 * How far down each sheet reaches when sheets fill the row limit (the rows
 * the sheets reach, summed): to the last row while they can, then the rest.
 */
const SPARSE_REACH = ((): number[] => {
  const reach = Array.from({ length: Math.floor(L.rows / LAST_ROW) }, () => LAST_ROW);
  const rest = L.rows - reach.length * LAST_ROW;
  return rest >= 1000 ? [...reach, rest] : reach;
})();

/**
 * A workbook of sheets reaching `SPARSE_REACH`, each with a cell every 500
 * rows of column A, `first` and `last` at its ends.
 */
function sparseColumn(first: number, last: number): Buffer {
  return workbook(
    SPARSE_REACH.map((reach) => {
      const cells: Array<[number, number]> = [[1, first]];
      for (let r = 500; r < reach; r += 500) cells.push([r, r]);
      cells.push([reach, last]);
      return worksheet(columnRows(1, cells));
    }),
  );
}

/** Rows of each sheet when the sheet limit's worth of sheets share the row limit. */
const TALL_ROWS = Math.floor(L.rows / L.sheets);

/**
 * Rows from one cell to the next on those sheets: as close as the element
 * limit (three a cell, and some for each sheet's parts) and the cell limit allow.
 */
const TALL_STEP = Math.ceil(
  TALL_ROWS /
    Math.min(Math.floor((L.elements - 10_000) / L.sheets / 3) - 10, Math.floor(L.cells / L.sheets)),
);

/** The limit's worth of tall sheets: the same value every `TALL_STEP` rows, `offset` in the first and last cell. */
function tallSheets(offset: number): Buffer {
  const cells: Array<[number, number]> = [[1, 1 + offset]];
  for (let r = 1 + TALL_STEP; r < TALL_ROWS; r += TALL_STEP) cells.push([r, 5]);
  cells.push([TALL_ROWS, 2 + offset]);
  const sheet = worksheet(columnRows(1, cells));
  return workbook(Array.from({ length: L.sheets }, () => sheet));
}

/** A workbook of one sheet of one cell a row: a unique value every 500 rows, 0 and 1 alternating between. */
function alternatingColumn(offset: number): Buffer {
  const cells: Array<[number, number]> = [];
  for (let r = 1; r <= ONE_PER_ROW; r++)
    cells.push([r, r % 500 === 0 ? 1_000_000 + r : (r + offset) % 2]);
  return workbook([worksheet(columnRows(1, cells))]);
}

/** One sheet named S of these cells, as a model. */
function sheetModel(
  cells: Iterable<{ r: number; c: number; value: number | string; styleKey?: string }>,
): SheetModel {
  const sheet: SheetModel = { name: 'S', rowCount: 0, colCount: 0, cells: {} };
  for (const cell of cells) {
    sheet.cells[cellKey(cell.r, cell.c)] = cell;
    sheet.rowCount = Math.max(sheet.rowCount, cell.r);
    sheet.colCount = Math.max(sheet.colCount, cell.c);
  }
  return sheet;
}

/** 25,000 rows of ten numbers; `changed`, one cell of every row but every 500th differs. */
function* rowGaps(changed: boolean): Generator<{ r: number; c: number; value: number }> {
  for (let r = 1; r <= 25_000; r++)
    for (let c = 1; c <= 10; c++)
      yield {
        r,
        c,
        value: r * 10 + c + (changed && r % 500 !== 0 && c === (r % 10) + 1 ? 0.5 : 0),
      };
}

/** Labels in column A and 20,000 numbers in the last column, down to the far corner. */
function* lastColumn(
  offset: number,
): Generator<{ r: number; c: number; value: number | string; styleKey?: string }> {
  yield { r: 1, c: 16_384, value: 'Total', styleKey: 'b' };
  for (let k = 0; k < 20_000; k++) {
    yield { r: 2 + k * 52, c: 1, value: `Line ${k}` };
    yield { r: 2 + k * 52, c: 16_384, value: k + offset };
  }
  yield { r: LAST_ROW, c: 16_384, value: 'corner' };
}

/** A paragraph of one run of `text`. */
const oneRun = (text: string): string => `<w:p><w:r><w:t>${text}</w:t></w:r></w:p>`;

/** A document of `middle` between a first and a last paragraph. */
function betweenParagraphs(middle: string): Buffer {
  return zip(documentParts(`${oneRun('first')}${middle}${oneRun('last')}<w:sectPr/>`));
}

export const CASES: OperationCases = {
  'diffDocs-moves': operationCase({
    operation: 'diffDocs',
    what: `two documents of ${L.paragraphs.toLocaleString('en-US')} paragraphs near the text limit that do not line up: every paragraph deleted and inserted, and alike to half of the other side's (move detection)`,
    prepare: () => {
      const x = family('xa', WORDS_PER_PARAGRAPH);
      const y = family('yb', WORDS_PER_PARAGRAPH);
      return docs(alternating(x, y, 'a'), alternating(y, x, 'b'));
    },
    run: ([a, b]) => diffDocs(a, b),
  }),

  'diffDocs-gaps': operationCase({
    operation: 'diffDocs',
    what: `two documents of ${L.paragraphs.toLocaleString('en-US')} paragraphs near the text limit, the same paragraph every 500 and 499 alike but different ones between (paragraph alignment)`,
    prepare: () => {
      const x = family('xa', WORDS_PER_PARAGRAPH - 2);
      const body = (tag: string): string[] =>
        Array.from({ length: L.paragraphs }, (_, k) =>
          k % 500 === 0 ? `anchor paragraph ${k}` : `${x} ${tag}${k} ${tag}${(k * 7) % 499}`,
        );
      return docs(body('a'), body('b'));
    },
    run: ([a, b]) => diffDocs(a, b),
  }),

  'diffDocs-words': operationCase({
    operation: 'diffDocs',
    what: `1,900 paragraphs of ${WORDS_PER_LONG_PARAGRAPH.toLocaleString('en-US')} words, each paired with the same words in reverse order, at the text limit (word-level diff)`,
    prepare: () => {
      const words = Array.from({ length: WORDS_PER_LONG_PARAGRAPH }, (_, i) =>
        i.toString(36).padStart(4, '0'),
      );
      return docs(anchored(words.join(' ')), anchored(words.toReversed().join(' ')));
    },
    run: ([a, b]) => diffDocs(a, b),
  }),

  'mergeDocs-insertions': operationCase({
    operation: 'mergeDocs',
    what: `both sides insert ${(L.paragraphs - 1).toLocaleString('en-US')} different paragraphs at the same place`,
    prepare: async () => {
      const base = await parseDocx(document(['The one paragraph of the starting point.']));
      const [main, branch] = await docs(
        [...numbered('main'), 'The one paragraph of the starting point.'],
        [...numbered('draft'), 'The one paragraph of the starting point.'],
      );
      return { base, main, branch };
    },
    run: ({ base, main, branch }) => mergeDocs(base, main, branch),
  }),

  'redlineDocx-reworded': operationCase({
    operation: 'redlineDocx',
    what: `${L.paragraphs.toLocaleString('en-US')} paragraphs near the text limit, every other one reworded, before a section break`,
    prepare: () => {
      const x = family('xa', WORDS_PER_PARAGRAPH - 3);
      const body = (changed: boolean): string =>
        Array.from(
          { length: L.paragraphs },
          (_, k) =>
            `<w:p><w:r><w:t>${x} p${k} ${changed && k % 2 ? 'changed' : 'kept'}</w:t></w:r></w:p>`,
        ).join('') + '<w:sectPr/>';
      return Promise.resolve({
        base: zip(documentParts(body(false))),
        head: zip(documentParts(body(true))),
      });
    },
    run: ({ base, head }) => redlineDocx(base, head, 'Benchmark', new Date('2026-12-10T00:00:00Z')),
  }),

  'redlineDocx-replaced-runs': operationCase({
    operation: 'redlineDocx',
    what: `a paragraph of ${LONG_PARAGRAPH_RUNS.toLocaleString('en-US')} runs (as many as the node limit allows) replaced by another as long: every run marked deleted, then inserted`,
    prepare: () =>
      Promise.resolve({
        base: zip(documentParts(longParagraph('x'))),
        head: zip(documentParts(longParagraph('y'))),
      }),
    run: ({ base, head }) => redlineDocx(base, head, 'Benchmark', new Date('2026-12-10T00:00:00Z')),
  }),

  'redlineDocx-deleted-runs': operationCase({
    operation: 'redlineDocx',
    what: `a paragraph of ${LONG_PARAGRAPH_RUNS.toLocaleString('en-US')} runs (as many as the node limit allows) deleted: every run marked deleted`,
    prepare: () =>
      Promise.resolve({
        base: betweenParagraphs(
          `<w:p>${'<w:r><w:t>x</w:t></w:r>'.repeat(LONG_PARAGRAPH_RUNS)}</w:p>`,
        ),
        head: betweenParagraphs(''),
      }),
    run: ({ base, head }) => redlineDocx(base, head, 'Benchmark', new Date('2026-12-10T00:00:00Z')),
  }),

  'diffWorkbooks-sparse-rows': operationCase({
    operation: 'diffWorkbooks',
    what: `sheets reaching ${SPARSE_REACH.map((reach) => reach.toLocaleString('en-US')).join(' and ')} rows (the row limit) with a cell every 500 rows, the first and last cells changed (anchors with empty rows between)`,
    prepare: () => workbooks(sparseColumn(1, 3), sparseColumn(2, 4)),
    run: ([a, b]) => diffWorkbooks(a, b),
  }),

  'diffWorkbooks-repeated-rows': operationCase({
    operation: 'diffWorkbooks',
    what: `one sheet of ${ONE_PER_ROW.toLocaleString('en-US')} rows of one cell (the element or the cell limit): a unique value every 500 rows, between them 0 and 1 alternating, out of step between the versions (similarity tables)`,
    prepare: () => workbooks(alternatingColumn(0), alternatingColumn(1)),
    run: ([a, b]) => diffWorkbooks(a, b),
  }),

  'diffWorkbooks-package': operationCase({
    operation: 'diffWorkbooks',
    what: `one sheet of ${ONE_PER_ROW.toLocaleString('en-US')} rows of one cell (the element or the cell limit), every row with a height of its own, a row inserted at the top and one hidden in the middle (the packages compared after the models, every row moved)`,
    prepare: () => workbooks(workbook([packageSheet(false)]), workbook([packageSheet(true)])),
    run: ([a, b]) => diffWorkbooks(a, b),
  }),

  'diffWorkbooks-sheets': operationCase({
    operation: 'diffWorkbooks',
    what: `two workbooks of ${L.sheets} sheets with no sheet name in common, every sheet holding the same ${Math.floor(L.cells / L.sheets) - 2} values (sheet matching)`,
    prepare: () => {
      const per = Math.floor(L.cells / L.sheets) - 2;
      // ten to a row, so the element limit is not reached first
      const rows: Array<[number, number]> = Array.from({ length: per / 10 }, (_, i) => [
        i + 1,
        10 * i + 1,
      ]);
      const sheet = worksheet(wideRows(10, 10, rows));
      const sheets = Array.from({ length: L.sheets }, () => sheet);
      return workbooks(workbook(sheets, 'Old'), workbook(sheets, 'New'));
    },
    run: ([a, b]) => diffWorkbooks(a, b),
  }),

  'diffWorkbooks-tall-sheets': operationCase({
    operation: 'diffWorkbooks',
    what: `${L.sheets} sheets sharing the row limit (${TALL_ROWS.toLocaleString('en-US')} rows each), the same cell every ${TALL_STEP} rows (as many as the element and cell limits allow), each sheet's first and last cell changed (row alignment tables)`,
    prepare: () => workbooks(tallSheets(0), tallSheets(10)),
    run: ([a, b]) => diffWorkbooks(a, b),
  }),

  'diffWorkbooks-row-gaps': operationCase({
    operation: 'diffWorkbooks',
    what: '25,000 rows of ten cells, one cell changed in every row but every 500th: gaps of 499 changed rows, paired by position past the alignment budget',
    prepare: () =>
      Promise.resolve([
        { sheets: [sheetModel(rowGaps(false))] },
        { sheets: [sheetModel(rowGaps(true))] },
      ] as [WorkbookModel, WorkbookModel]),
    run: ([a, b]) => diffWorkbooks(a, b),
  }),

  'diffWorkbooks-last-column': operationCase({
    operation: 'diffWorkbooks',
    what: 'one sheet reaching its far corner, 20,000 changed numbers in the last column (XFD) labelled from column A and a header in row 1',
    prepare: () =>
      Promise.resolve([
        { sheets: [sheetModel(lastColumn(0))] },
        { sheets: [sheetModel(lastColumn(1))] },
      ] as [WorkbookModel, WorkbookModel]),
    run: ([a, b]) => diffWorkbooks(a, b),
  }),

  'diffWorkbooks-far-corner': operationCase({
    operation: 'diffWorkbooks',
    // The cells sit in the first ten columns: the parser walks every column up to a row's
    // last cell (exceljs), so 75,000 rows ending in column XFD take minutes to read.
    what: `one sheet reaching its far corner (XFD${LAST_ROW}) with ${(L.cells - 10).toLocaleString('en-US')} cells in ten columns, spread down to the last row, every one changed`,
    prepare: () => {
      const rowsUsed = (L.cells - 10) / 10;
      const step = Math.floor((LAST_ROW - 1) / rowsUsed);
      const corner = `<row r="${LAST_ROW}"><c r="${letters(LAST_COLUMN)}${LAST_ROW}"><v>0</v></c></row>`;
      const build = (offset: number): Buffer => {
        const rows: Array<[number, number]> = [];
        for (let k = 0; k < rowsUsed - 1; k++) rows.push([1 + k * step, 10 * k + offset]);
        const data = wideRows(10, 10, rows).replace('</sheetData>', `${corner}</sheetData>`);
        return workbook([worksheet(data)]);
      };
      return workbooks(build(0), build(1));
    },
    run: ([a, b]) => diffWorkbooks(a, b),
  }),
};
