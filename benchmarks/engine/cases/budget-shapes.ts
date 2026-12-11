/**
 * The review's shapes at the merge budget (review 9, item 10): the merge,
 * written, read back and self-checked, on workbooks the budget lets through
 * that are built otherwise than `merges.ts`'s records. Each sits just under
 * the budget as it counts now (empty cells with a format among the cells),
 * checked when it is loaded, except SUMIFS over whole columns, which the
 * recalculation's own guard stops first: that one is at the most rows it
 * lets through. Main changes every 7th number and the draft every 11th text,
 * unless a shape says otherwise.
 */
import {
  checkMergeBudget,
  DEFAULT_LIMITS,
  MERGE_CELLS,
  MERGE_TEXT_PER_CELL,
  mergeCount,
  mergeSize,
} from '../../../src/engine/common/limits';
import { xlsxEngine } from '../../../src/engine/xlsx/engine';
import { recalcNotice } from '../../../src/engine/xlsx/recalc';
import type { WorkbookModel } from '../../../src/engine/xlsx/types';
import { type Part, workbookParts, worksheet, zip } from '../files';
import { operationCase, type OperationCases } from './types';
import { type Loaded, loadWorkbooks, type MergeInput } from './writes';

type Side = 'base' | 'main' | 'draft';

/** How many times a merge evaluates a workbook: each of its three files calibrated, then the result. */
const MERGE_EVALUATIONS = 4;

/** One side's sheets, and what the budget counts in them. */
class Sheets {
  cells = 0;
  formulas = 0;
  characters = 0;
  readonly parts: string[] = [];
  private rows: string[] = [];
  private row: string[] = [];

  text(at: string, text: string): void {
    this.cells++;
    this.characters += text.length;
    this.row.push(`<c r="${at}" t="inlineStr"><is><t>${text}</t></is></c>`);
  }

  number(at: string, value: number): void {
    this.cells++;
    this.row.push(`<c r="${at}"><v>${value}</v></c>`);
  }

  /** A formula; `written` is how the cell writes it (a shared formula's member writes none), `formula` what it reads as. */
  formula(at: string, formula: string, written = `<f>${formula}</f>`): void {
    this.cells++;
    this.formulas++;
    this.characters += formula.length;
    this.row.push(`<c r="${at}">${written}<v>0</v></c>`);
  }

  /** An empty cell with a format. */
  formatted(at: string): void {
    this.cells++;
    this.row.push(`<c r="${at}" s="1"/>`);
  }

  endRow(): void {
    this.rows.push(`<row r="${this.rows.length + 1}">${this.row.join('')}</row>`);
    this.row = [];
  }

  endSheet(): void {
    this.parts.push(worksheet(`<sheetData>${this.rows.join('')}</sheetData>`));
    this.rows = [];
  }

  get count(): number {
    return mergeCount({
      cells: this.cells,
      formulas: this.formulas,
      characters: this.characters,
    });
  }
}

const column = (i: number): string => {
  let s = '';
  for (let n = i + 1; n > 0; n = Math.floor((n - 1) / 26))
    s = String.fromCodePoint(65 + ((n - 1) % 26)) + s;
  return s;
};

interface Shape {
  what: string;
  /** one side at `n` (rows, or sheets) */
  build(side: Side, n: number): Sheets;
  /** a fixed size, when another guard stops the shape before the budget does */
  fixed?: number;
}

/** Records of a text in A and a number in B, Main changing every 7th number and the draft every 11th text, and `more` after them. */
function records(n: number, side: Side, more: (sheets: Sheets, r: number) => void): Sheets {
  const sheets = new Sheets();
  for (let r = 1; r <= n; r++) {
    sheets.text(`A${r}`, `${side === 'draft' && r % 11 === 0 ? 'd' : 'r'}${r}`);
    sheets.number(`B${r}`, side === 'main' && r % 7 === 0 ? r + 1 : r);
    more(sheets, r);
    sheets.endRow();
  }
  sheets.endSheet();
  return sheets;
}

const SHAPES: Record<string, Shape> = {
  sumifs: {
    what: 'a key (1,000 distinct) in A, a number in B, and SUMIFS($B:$B,$A:$A,A1) in C, the most rows the recalculation’s guard lets a merge recalculate (it evaluates the workbook four times, and has half the budget)',
    fixed: 2_790,
    build: (side, n) => {
      const sheets = new Sheets();
      for (let r = 1; r <= n; r++) {
        sheets.text(`A${r}`, `${side === 'draft' && r % 11 === 0 ? 'd' : 'k'}${r % 1000}`);
        sheets.number(`B${r}`, side === 'main' && r % 7 === 0 ? r + 1 : r);
        sheets.formula(`C${r}`, `SUMIFS($B:$B,$A:$A,A${r})`);
        sheets.endRow();
      }
      sheets.endSheet();
      return sheets;
    },
  },
  rolling: {
    what: 'a text, a number and SUM of the last 100 numbers in each row',
    build: (side, n) =>
      records(n, side, (sheets, r) =>
        sheets.formula(`C${r}`, `SUM(B${Math.max(1, r - 99)}:B${r})`),
      ),
  },
  styled: {
    what: 'a text and two numbers in each row, and two empty cells with a format after them',
    build: (side, n) =>
      records(n, side, (sheets, r) => {
        sheets.number(`C${r}`, r);
        sheets.formatted(`D${r}`);
        sheets.formatted(`E${r}`);
      }),
  },
  sheets: {
    what: 'sheets of 1,000 rows of two numbers and B*2, Main changing B5 and the draft B9 on each',
    build: (side, n) => {
      const sheets = new Sheets();
      for (let s = 0; s < n; s++) {
        for (let r = 1; r <= 1000; r++) {
          sheets.number(`A${r}`, r);
          const changed = (side === 'main' && r === 5) || (side === 'draft' && r === 9);
          sheets.number(`B${r}`, changed ? r + 100 : r);
          sheets.formula(`C${r}`, `B${r}*2`);
          sheets.endRow();
        }
        sheets.endSheet();
      }
      return sheets;
    },
  },
  colins: {
    what: '80 columns of numbers, Main inserting a column at C (every cell after it moves), the draft changing every 11th row’s A',
    build: (side, n) => {
      const sheets = new Sheets();
      for (let r = 1; r <= n; r++) {
        for (let c = 0; c < 80; c++) {
          const at = side === 'main' && c >= 2 ? c + 1 : c;
          sheets.number(
            `${column(at)}${r}`,
            c === 0 && side === 'draft' && r % 11 === 0 ? -r : r * 100 + c,
          );
        }
        sheets.endRow();
      }
      sheets.endSheet();
      return sheets;
    },
  },
  shared: {
    what: 'a text, a number and one shared formula, B*2+LEN(A), down the whole of C',
    build: (side, n) =>
      records(n, side, (sheets, r) =>
        sheets.formula(
          `C${r}`,
          `B${r}*2+LEN(A${r})`,
          r === 1
            ? `<f t="shared" ref="C1:C${n}" si="0">B1*2+LEN(A1)</f>`
            : '<f t="shared" si="0"/>',
        ),
      ),
  },
  sharedwide: {
    what: 'the shared formula, every other row changed on both sides, Main adding an empty row in 500 and the draft deleting a record in 900',
    build: (side, n) => {
      const sheets = new Sheets();
      const ids: Array<number | null> = [];
      for (let id = 1; id <= n; id++) {
        if (side === 'draft' && id % 900 === 451 && id % 2 === 1) continue;
        ids.push(id);
        if (side === 'main' && id % 500 === 0) ids.push(null);
      }
      ids.forEach((id, i) => {
        const r = i + 1;
        if (id !== null) {
          sheets.text(`A${r}`, `${side === 'draft' && id % 2 === 0 ? 'd' : 'r'}${id}`);
          sheets.number(`B${r}`, side === 'main' && id % 2 === 0 ? id + 1 : id);
          sheets.formula(
            `C${r}`,
            `B${r}*2+LEN(A${r})`,
            r === 1
              ? `<f t="shared" ref="C1:C${ids.length}" si="0">B1*2+LEN(A1)</f>`
              : '<f t="shared" si="0"/>',
          );
        }
        sheets.endRow();
      });
      sheets.endSheet();
      return sheets;
    },
  },
};

const STYLES = `<?xml version="1.0" encoding="UTF-8"?><styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><fonts count="1"><font><sz val="11"/><name val="Calibri"/></font></fonts><fills count="2"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill></fills><borders count="1"><border><left/><right/><top/><bottom/><diagonal/></border></borders><cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs><cellXfs count="2"><xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/><xf numFmtId="4" fontId="0" fillId="0" borderId="0" xfId="0" applyNumberFormat="1"/></cellXfs></styleSheet>`;

/** The workbook of these sheets, with a styles part for the cells with a format. */
function workbookOf(sheets: string[]): Buffer {
  const parts: Part[] = workbookParts(sheets).map((part) => {
    if (part.name === '[Content_Types].xml')
      return {
        name: part.name,
        content: String(part.content).replace(
          '</Types>',
          '<Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/></Types>',
        ),
      };
    if (part.name === 'xl/_rels/workbook.xml.rels')
      return {
        name: part.name,
        content: String(part.content).replace(
          '</Relationships>',
          '<Relationship Id="rIdStyles" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/></Relationships>',
        ),
      };
    return part;
  });
  return zip([...parts, { name: 'xl/styles.xml', content: STYLES }]);
}

/** The size at which the largest side counts just under the budget: estimated from a small one, then corrected once. */
function sizeFor(shape: Shape): number {
  if (shape.fixed) return shape.fixed;
  const largest = (n: number): number =>
    Math.max(...(['base', 'main', 'draft'] as const).map((side) => shape.build(side, n).count));
  const target = 0.995 * MERGE_CELLS;
  const small = shape === SHAPES.sheets ? 5 : 1000;
  const guess = Math.floor((target * small) / largest(small));
  return Math.floor((guess * target) / largest(guess));
}

function filesOf(shape: Shape): MergeInput {
  const n = sizeFor(shape);
  const side = (which: Side): Buffer => workbookOf(shape.build(which, n).parts);
  return { base: side('base'), main: side('main'), branch: side('draft') };
}

/** The models, checked to sit within 2% under the budget (unless the shape's size is fixed), as the server holds them. */
async function loaded(shape: Shape, files: MergeInput): Promise<Loaded<WorkbookModel>> {
  const input = await loadWorkbooks(files);
  checkMergeBudget(input.models, DEFAULT_LIMITS);
  const largest = Math.max(...input.models.map((model) => mergeCount(mergeSize(model))));
  if (!shape.fixed && largest < 0.98 * MERGE_CELLS)
    throw new Error(`the case counts ${largest}, not just under the budget of ${MERGE_CELLS}`);
  // a shape the recalculation's guard sizes is recalculated by the merge
  const notice = shape.fixed ? recalcNotice(input.models[0], MERGE_EVALUATIONS) : null;
  if (notice) throw new Error(`the merge would not recalculate the case: ${notice}`);
  return input;
}

/** Merge, write, read back and self-check, as the server does, with whichever writer the merge picks. */
async function merged(input: Loaded<WorkbookModel>): Promise<unknown> {
  const result = xlsxEngine.merge(...input.models, {});
  if (result.unresolved.length)
    throw new Error(`expected no conflicts, got ${result.unresolved.length}`);
  const written = await result.write(input.files);
  const check = result.selfCheck(await xlsxEngine.parse(written.buffer));
  if (!check.ok) throw new Error(`self-check failed: ${check.residue.slice(0, 3).join('; ')}`);
  return check;
}

const shapeCase = (shape: Shape) =>
  operationCase({
    operation:
      'three-way merge at the merge budget, the review’s shapes: written, read back, self-checked',
    what: `${shape.what} (budget ${MERGE_CELLS.toLocaleString('en-US')}: each formula twice, every ${MERGE_TEXT_PER_CELL} characters as one more, empty cells with a format as cells)`,
    prepare: async (): Promise<MergeInput> => filesOf(shape),
    load: (files: MergeInput) => loaded(shape, files),
    run: merged,
  });

export const CASES: OperationCases = Object.fromEntries(
  Object.entries(SHAPES).map(([name, shape]) => [`budget-shape-${name}`, shapeCase(shape)]),
);
