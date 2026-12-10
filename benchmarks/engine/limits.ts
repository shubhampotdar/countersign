/**
 * The files an attacker would send against the default limits: each is built
 * just inside every limit it touches, so the engine accepts it, and read in a
 * fresh process that reports how long the read took and how far it grew the
 * process's memory (peak resident set size during the read, less the size
 * just before it). The defaults in `src/engine/common/limits.ts` are set so
 * that no case here grows memory by more than 1.5 GB or takes more than 30 s;
 * `RESULTS.md` records a run.
 *
 * Usage: npx tsx benchmarks/engine/limits.ts [case ...]
 */
import { spawnSync } from 'node:child_process';
import { mkdtempSync, readFileSync, rmSync, writeFileSync } from 'node:fs';
import { tmpdir } from 'node:os';
import { join } from 'node:path';
import { DEFAULT_LIMITS } from '../../src/engine/common/limits';
import {
  documentParts,
  ONE_CELL,
  type Part,
  SPREADSHEET,
  workbookParts,
  worksheet,
  zip,
} from './files';

const L = DEFAULT_LIMITS;
const MB = 1024 * 1024;

/** A1-style column letters. */
function letters(col: number): string {
  let out = '';
  for (let c = col; c > 0; c = Math.floor((c - 1) / 26))
    out = String.fromCharCode(65 + ((c - 1) % 26)) + out;
  return out;
}

/** `count` cells laid out ten to a row from row 1, each written by `cell(ref, i)`. */
function sheetData(count: number, cell: (ref: string, i: number) => string): string {
  const rows: string[] = [];
  for (let i = 0; i < count; i += 10) {
    const r = 1 + i / 10;
    const cells: string[] = [];
    for (let j = 0; j < 10 && i + j < count; j++) cells.push(cell(`${letters(j + 1)}${r}`, i + j));
    rows.push(`<row r="${r}">${cells.join('')}</row>`);
  }
  return `<sheetData>${rows.join('')}</sheetData>`;
}

/** `total` cells spread over `sheets` worksheets. */
function spread(total: number, sheets: number, cell: (ref: string, i: number) => string): string[] {
  return Array.from({ length: sheets }, () =>
    worksheet(sheetData(Math.ceil(total / sheets), cell)),
  );
}

const workbook = (sheets: string[], workbookExtra = '', extra: Part[] = []): Buffer =>
  zip([...workbookParts(sheets, workbookExtra), ...extra]);

const styles = (inner: string): Part => ({
  name: 'xl/styles.xml',
  content: `<?xml version="1.0" encoding="UTF-8"?><styleSheet xmlns="${SPREADSHEET}">${inner}</styleSheet>`,
});

/** `count` empty rows. */
const emptyRows = (count: number): string =>
  Array.from({ length: count }, (_, i) => `<row r="${i + 1}"/>`).join('');

/** The last row a sheet can have. */
const LAST_ROW = 1_048_576;

/**
 * Sheets of empty rows reaching `reach` rows together (each sheet ends with
 * a cell in its last row), holding up to `elements` row elements, the
 * shorter sheets filled first; `after` goes after the first sheet's rows
 * (merged ranges, say).
 */
function emptyRowSheets(elements: number, after = '', reach = L.rows): string[] {
  const reaches: number[] = [];
  for (let left = reach; left > 0; left -= LAST_ROW) reaches.push(Math.min(LAST_ROW, left));
  const per = new Map<number, number>();
  let left = elements;
  for (let i = reaches.length - 1; i >= 0; i--) {
    per.set(i, Math.max(0, Math.min(reaches[i] - 1, left - 3 * (i + 1))));
    left -= (per.get(i) ?? 0) + 3;
  }
  return reaches.map((lastRow, i) =>
    worksheet(
      `<sheetData>${emptyRows(per.get(i) ?? 0)}<row r="${lastRow}"><c r="A${lastRow}"><v>1</v></c></row></sheetData>${i === 0 ? after : ''}`,
    ),
  );
}

/** Sheets with one cell in the last column, as many as reach the column limit. */
const wideSheets = (count = Math.floor(L.columns / 16_384)): string[] =>
  Array.from({ length: count }, () =>
    worksheet('<sheetData><row r="1"><c r="XFD1"><v>1</v></c></row></sheetData>'),
  );

/** Shared strings nothing uses, `length` characters in all, each as long as allowed: ExcelJS still holds them. */
function unusedStrings(length: number): Part {
  const count = Math.ceil(length / L.stringLength);
  const each = 'u'.repeat(Math.floor(length / count));
  return {
    name: 'xl/sharedStrings.xml',
    content: `<sst xmlns="${SPREADSHEET}">${`<si><t>${each}</t></si>`.repeat(count)}</sst>`,
  };
}

/** `count` internal hyperlinks. */
const hyperlinks = (count: number): string =>
  Array.from(
    { length: count },
    (_, i) => `<hyperlink ref="A${(i % 1_000_000) + 1}" location="S1!A1"/>`,
  ).join('');

/** A formula cell with a text result, `text` characters of formula and result together. */
function formulaCell(text: number): (ref: string) => string {
  const result = 'r'.repeat(Math.floor(text / 2));
  const formula = `"${'f'.repeat(Math.max(1, text - result.length - 4))}"&amp;"r"`;
  return (ref) => `<c r="${ref}" t="str"><f>${formula}</f><v>${result}</v></c>`;
}

/** Merged ranges of 1,000 cells each, `cells` cells in all, below row 1. */
function mergedCells(cells: number, count = Math.floor(cells / 1000)): string {
  // each range ten columns wide, as tall as its share of the cells
  const height = Math.max(1, Math.floor(cells / count / 10));
  const ranges = Array.from(
    { length: count },
    (_, i) => `<mergeCell ref="A${i * height + 2}:J${(i + 1) * height + 1}"/>`,
  );
  return `<mergeCells count="${count}">${ranges.join('')}</mergeCells>`;
}

/** Images that bring a package's unpacked size up to the limit, in parts no larger than the part limit. */
function ballast(xml: (string | Part)[]): Part[] {
  const used = xml.reduce(
    (sum, part) => sum + Buffer.byteLength(typeof part === 'string' ? part : String(part.content)),
    0,
  );
  const left = L.uncompressedBytes - used - 4 * MB;
  const parts = Math.ceil(left / L.partBytes);
  return Array.from({ length: parts }, (_, i) => ({
    name: `xl/media/image${i + 1}.png`,
    content: Buffer.alloc(Math.floor(left / parts), 0xff),
  }));
}

/** A document body with `elements` elements in 100,000 paragraphs and `text` characters counted. */
/** A body of `nodes` XML nodes: paragraphs of runs, each run two elements and a run of text. */
function documentBody(nodes: number, text: number): string {
  const paragraphs = L.paragraphs - 10;
  const runs = Math.max(1, Math.floor((nodes - 1000 - paragraphs) / paragraphs / 3));
  // a paragraph's text is counted twice: for the paragraph and for its runs
  const length = Math.max(1, Math.floor(text / 2 / paragraphs / runs) - 1);
  const paragraph = `<w:p>${`<w:r><w:t>${'t'.repeat(length)}</w:t></w:r>`.repeat(runs)}</w:p>`;
  return paragraph.repeat(paragraphs);
}

export interface Case {
  kind: 'xlsx' | 'docx';
  /** What the file is built to hit. */
  what: string;
  build(): Buffer;
}

export const CASES: Record<string, Case> = {
  'cells-numbers': {
    kind: 'xlsx',
    what: `${L.cells.toLocaleString('en-US')} number cells`,
    build: () => workbook(spread(L.cells - 10, 4, (ref, i) => `<c r="${ref}"><v>${i}</v></c>`)),
  },
  'cells-formulas-text': {
    kind: 'xlsx',
    what: 'formulas with text results, as many as the cell and element limits allow, at the text limit',
    build: () => {
      const cells = Math.min(L.cells, Math.floor((L.elements - 2000) / 3.1)) - 10;
      return workbook(spread(cells, 8, formulaCell(Math.floor(L.text / cells) - 4)));
    },
  },
  'cells-merged': {
    kind: 'xlsx',
    what: 'the cell limit as merged ranges (ExcelJS makes a cell for each)',
    build: () => {
      return workbook([worksheet(`${ONE_CELL}${mergedCells(L.cells - 1)}`)]);
    },
  },
  'cells-validation': {
    kind: 'xlsx',
    what: 'the cell limit as one data validation range',
    build: () =>
      workbook([
        worksheet(
          `${ONE_CELL}<dataValidations count="1"><dataValidation type="whole" sqref="A2:J${L.cells / 10}"><formula1>0</formula1></dataValidation></dataValidations>`,
        ),
      ]),
  },
  'cells-name': {
    kind: 'xlsx',
    what: 'the cell limit as one defined name',
    build: () =>
      workbook(
        [worksheet(ONE_CELL)],
        `<definedNames><definedName name="All">S1!$A$2:$J$${L.cells / 10}</definedName></definedNames>`,
      ),
  },
  merges: {
    kind: 'xlsx',
    what: `${L.mergedRanges.toLocaleString('en-US')} merged ranges in one sheet (ExcelJS checks each against all)`,
    build: () => {
      const ranges = Array.from(
        { length: L.mergedRanges },
        (_, i) => `<mergeCell ref="A${i + 2}:B${i + 2}"/>`,
      );
      return workbook([
        worksheet(
          `${ONE_CELL}<mergeCells count="${L.mergedRanges}">${ranges.join('')}</mergeCells>`,
        ),
      ]);
    },
  },
  rows: {
    kind: 'xlsx',
    what: `${L.rows.toLocaleString('en-US')} rows: a sheet reaching the last row beside one reaching the rest, as many empty rows as that allows`,
    build: () => workbook(emptyRowSheets(L.elements - 1000)),
  },
  columns: {
    kind: 'xlsx',
    what: `${L.columns.toLocaleString('en-US')} columns: a cell in the last column of ${L.columns / 16_384} sheets`,
    build: () => workbook(wideSheets()),
  },
  'column-formats': {
    kind: 'xlsx',
    what: `whole-width column formats on ${L.sheets} sheets (clipped to the cells in ExcelJS's copy)`,
    build: () =>
      workbook(
        Array.from({ length: L.sheets }, () =>
          worksheet(`<cols><col min="1" max="16384" width="9" customWidth="1"/></cols>${ONE_CELL}`),
        ),
      ),
  },
  sheets: {
    kind: 'xlsx',
    what: `${L.sheets} sheets sharing the cell limit`,
    build: () =>
      workbook(
        spread(L.cells - L.sheets * 10, L.sheets, (ref, i) => `<c r="${ref}"><v>${i}</v></c>`),
      ),
  },
  'orphan-parts': {
    kind: 'xlsx',
    what: `${(L.zipEntries - 10).toLocaleString('en-US')} worksheet parts no sheet names (ExcelJS reads each)`,
    build: () =>
      workbook(
        [worksheet(ONE_CELL)],
        '',
        Array.from({ length: L.zipEntries - 10 }, (_, i) => ({
          name: `xl/worksheets/sheet${i + 2}.xml`,
          content: worksheet(ONE_CELL),
        })),
      ),
  },
  'elements-hyperlinks': {
    kind: 'xlsx',
    what: 'the element limit as hyperlinks',
    build: () => {
      const per = Math.floor((L.elements - 1000) / 4);
      const sheet = worksheet(`${ONE_CELL}<hyperlinks>${hyperlinks(per)}</hyperlinks>`);
      return workbook([sheet, sheet, sheet, sheet]);
    },
  },
  'elements-styles': {
    kind: 'xlsx',
    what: 'the element limit as cell formats in the styles part',
    build: () => {
      const xfs = '<xf/>'.repeat(L.elements - 1000);
      return workbook([worksheet(ONE_CELL)], '', [
        styles(
          `<fonts count="1"><font/></fonts><fills count="1"><fill/></fills><borders count="1"><border/></borders><cellXfs>${xfs}</cellXfs>`,
        ),
      ]);
    },
  },
  'elements-strings': {
    kind: 'xlsx',
    what: 'the element limit as shared strings',
    build: () => {
      const strings = '<si><t>a</t></si>'.repeat(Math.floor((L.elements - 1000) / 2));
      return workbook([worksheet(ONE_CELL)], '', [
        { name: 'xl/sharedStrings.xml', content: `<sst xmlns="${SPREADSHEET}">${strings}</sst>` },
      ]);
    },
  },
  'elements-ignored': {
    kind: 'xlsx',
    what: 'the element limit as elements ExcelJS skips',
    build: () => {
      const per = Math.floor((L.elements - 1000) / 4);
      const sheet = worksheet(`${ONE_CELL}<extLst>${'<ext/>'.repeat(per)}</extLst>`);
      return workbook([sheet, sheet, sheet, sheet]);
    },
  },
  'number-formats': {
    kind: 'xlsx',
    what: `a ${L.formatLength}-character number format shown by cells up to the text limit`,
    build: () => {
      const code = `&quot;${'x'.repeat(L.formatLength - 3)}&quot;0`;
      const cells = Math.floor(L.text / (L.formatLength + 8)) - 10;
      return workbook(
        spread(cells, 4, (ref, i) => `<c r="${ref}" s="1"><v>${i}</v></c>`),
        '',
        [
          styles(
            `<numFmts count="1"><numFmt numFmtId="164" formatCode="${code}"/></numFmts><fonts count="1"><font/></fonts><fills count="1"><fill/></fills><borders count="1"><border/></borders><cellStyleXfs count="1"><xf/></cellStyleXfs><cellXfs count="2"><xf/><xf numFmtId="164" applyNumberFormat="1"/></cellXfs>`,
          ),
        ],
      );
    },
  },
  'rich-text': {
    kind: 'xlsx',
    what: 'one shared rich text shown by cells up to the text limit',
    build: () => {
      const cells = Math.min(L.cells, Math.floor(L.elements / 2.2)) - 10;
      const length = Math.floor(L.text / cells) - 2;
      const strings = `<sst xmlns="${SPREADSHEET}"><si><r><t>${'a'.repeat(length - 1)}</t></r><r><t>b</t></r></si></sst>`;
      return workbook(
        spread(cells, 4, (ref) => `<c r="${ref}" t="s"><v>0</v></c>`),
        '',
        [{ name: 'xl/sharedStrings.xml', content: strings }],
      );
    },
  },
  'worst-workbook-rows': {
    kind: 'xlsx',
    what: 'the worst mix found: the row limit as empty rows on two sheets, the cell limit as merged ranges, the text limit as shared strings nothing uses, the column limit as cells, the elements left as hyperlinks, media to the size limit',
    build: () => {
      const wide = wideSheets(Math.floor(L.columns / 16_384) - 1);
      // the elements the rows leave go to hyperlinks
      const strings = unusedStrings(L.text - 1000);
      const links =
        L.elements -
        (L.rows - wide.length) -
        L.mergedRanges -
        2 * Math.ceil(L.text / L.stringLength) -
        10 * wide.length -
        5000;
      wide[0] = wide[0].replace(
        '</sheetData>',
        `</sheetData><hyperlinks>${hyperlinks(links)}</hyperlinks>`,
      );
      // the merged ranges sit within the tall sheets' rows; the wide sheets' one row each comes off them
      const sheets = [
        ...emptyRowSheets(
          L.elements - L.mergedRanges - 4000,
          mergedCells(L.cells - 10, L.mergedRanges),
          LAST_ROW - wide.length,
        ),
        ...wide,
      ];
      return workbook(sheets, '', [strings, ...ballast([...sheets, strings])]);
    },
  },
  'worst-workbook-formulas': {
    kind: 'xlsx',
    what: 'the previous worst mix: one sheet of empty rows to the last row, formula cells with text to the element and text limits, the rest of the cell limit as merged ranges, media to the size limit',
    build: () => {
      // elements are shared by rows and cells: settle the split by trying
      let formulaCells = 0;
      let empty = 0;
      let merged = 0;
      for (let round = 0; round < 20; round++) {
        merged = L.cells - formulaCells - 10;
        const mergedRows = Math.floor(merged / L.mergedRanges / 10) * L.mergedRanges;
        empty = LAST_ROW - Math.ceil(formulaCells / 40) * 4 - mergedRows - 200;
        formulaCells = Math.floor((L.elements - empty - L.mergedRanges - 4000) / 3.1);
      }
      const sheets = [
        worksheet(`<sheetData>${emptyRows(empty)}</sheetData>`),
        ...spread(formulaCells, 4, formulaCell(Math.floor(L.text / formulaCells) - 4)),
        worksheet(`${ONE_CELL}${mergedCells(merged, L.mergedRanges)}`),
      ];
      return workbook(sheets, '', ballast(sheets));
    },
  },
  'worst-workbook-cells': {
    kind: 'xlsx',
    what: 'the cell and text limits as formula cells with text, other elements as hyperlinks, media to the size limit',
    build: () => {
      const formulaCells = Math.min(L.cells, Math.floor((L.elements - 2000) / 3.1)) - 10;
      const links = L.elements - Math.ceil(formulaCells * 3.1) - 2000;
      const sheets = [
        ...spread(formulaCells, 4, formulaCell(Math.floor(L.text / formulaCells) - 4)),
        worksheet(`${ONE_CELL}<hyperlinks>${hyperlinks(Math.max(0, links))}</hyperlinks>`),
      ];
      return workbook(sheets, '', ballast(sheets));
    },
  },
  'worst-document': {
    kind: 'docx',
    what: 'the document node and text limits, media to the size limit',
    build: () => {
      const parts = documentParts(documentBody(L.documentNodes, L.text));
      return zip([...parts, ...ballast(parts.map((part) => String(part.content)))]);
    },
  },
  'document-nodes': {
    kind: 'docx',
    what: `${L.documentNodes.toLocaleString('en-US')} nodes in the document part`,
    build: () => zip(documentParts(documentBody(L.documentNodes, L.text))),
  },
  'document-text': {
    kind: 'docx',
    what: 'the text limit in a document (its text is counted for paragraphs and for runs)',
    build: () => {
      const paragraphs = L.paragraphs - 10;
      const text = Math.floor(L.text / 2 / paragraphs) - 10;
      const paragraph = `<w:p><w:r><w:t>${'t'.repeat(text)}</w:t></w:r></w:p>`;
      return zip(documentParts(paragraph.repeat(paragraphs)));
    },
  },
  parts: {
    kind: 'xlsx',
    what: `${(L.zipEntries - 10).toLocaleString('en-US')} parts filling the size limit`,
    build: () => {
      const count = L.zipEntries - 10;
      const size = Math.floor((L.uncompressedBytes - MB) / count);
      const media = Array.from({ length: count }, (_, i) => ({
        name: `xl/media/image${i}.bin`,
        content: Buffer.alloc(size, i & 0xff),
      }));
      return workbook([worksheet(ONE_CELL)], '', media);
    },
  },
};

/** Read one built file in this process and print what it cost. */
async function readOne(kind: string, path: string): Promise<void> {
  const file = readFileSync(path);
  const { parseXlsx } = await import('../../src/engine/xlsx/parse');
  const { parseDocx } = await import('../../src/engine/docx/parse');
  const before = process.memoryUsage().rss;
  const started = performance.now();
  let outcome = 'accepted';
  try {
    await (kind === 'xlsx' ? parseXlsx(file) : parseDocx(file));
  } catch (error) {
    outcome = `refused: ${(error as Error).message}`;
  }
  const ms = performance.now() - started;
  const peak = process.resourceUsage().maxRSS * 1024;
  console.log(JSON.stringify({ ms, growth: peak - before, outcome, bytes: file.length }));
}

export function main(): void {
  if (process.argv[2] === '--read') {
    void readOne(process.argv[3], process.argv[4]);
    return;
  }
  const names = process.argv.length > 2 ? process.argv.slice(2) : Object.keys(CASES);
  const dir = mkdtempSync(join(tmpdir(), 'countersign-limits-'));
  console.log('| Case | File | Time | Memory growth | Outcome |');
  console.log('| --- | --- | --- | --- | --- |');
  try {
    for (const name of names) {
      const spec = CASES[name];
      if (!spec) throw new Error(`No case ${name}`);
      const path = join(dir, `${name}.${spec.kind}`);
      writeFileSync(path, spec.build());
      const run = spawnSync('npx', ['tsx', import.meta.filename, '--read', spec.kind, path], {
        encoding: 'utf8',
        timeout: 120_000,
      });
      const last = (run.stdout || '').trim().split('\n').pop() ?? '';
      if (run.error || run.status !== 0 || !last.startsWith('{')) {
        console.log(
          `| ${name}: ${spec.what} | | | | did not finish: ${run.error?.message ?? run.stderr.slice(-300)} |`,
        );
        continue;
      }
      const result = JSON.parse(last) as {
        ms: number;
        growth: number;
        outcome: string;
        bytes: number;
      };
      console.log(
        `| ${name}: ${spec.what} | ${(result.bytes / MB).toFixed(1)} MB | ${(result.ms / 1000).toFixed(1)} s | ${Math.round(result.growth / MB)} MB | ${result.outcome.slice(0, 160)} |`,
      );
    }
  } finally {
    rmSync(dir, { recursive: true, force: true });
  }
}

if (process.argv[1] === import.meta.filename) main();
