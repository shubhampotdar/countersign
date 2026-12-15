/**
 * Merges at the worst shapes found for the merge budget (`MERGE_CELLS`,
 * review 8, item 7). Each is one sheet (one sheet costs more than the same
 * cells over several) of records, a row each: a text, a number and, where
 * the case says, a formula reading both. Both sides change rows and insert
 * rows, the draft deletes some, and nothing conflicts. Each case's largest
 * workbook sits just under the budget, checked when it is made. Found by
 * trying shapes: one sheet of 399,000 plain cells took 28.5 s and a 1,334 MB
 * peak, and of 498,000 ran out of memory, before the budget.
 */
import {
  checkMergeBudget,
  DEFAULT_LIMITS,
  MERGE_CELLS,
  mergeCount,
  mergeSize,
} from '../../../src/engine/common/limits';
import type { WorkbookModel } from '../../../src/engine/xlsx/types';
import { workbookParts, worksheet, zip } from '../files';
import { operationCase, type OperationCases } from './types';
import { type Loaded, loadWorkbooks, type MergeInput, mergeWorkbooks, sheetName } from './writes';

interface Shape {
  /** characters in each record's text */
  text: number;
  formulas: boolean;
  /** every other record changed on both sides (Main's number, the draft's text), not every 7th and 11th */
  wide: boolean;
  /** the draft adds a sheet, so the rebuild writer writes the whole workbook */
  rebuild: boolean;
}

interface Entry {
  id: number;
  text: string;
  value: number;
}

const FORMULA = (r: number): string => `B${r}*2+LEN(A${r})`;

/** A record's text: its tag and id, padded to `length` with letters that are not ASCII. */
const textOf = (id: number, tag: string, length: number): string =>
  `${tag}${String(id).padStart(8, '0')}${'é'.repeat(Math.max(0, length - 9))}`;

/** Records whose largest side counts just under the budget for this shape. */
function recordsFor(shape: Shape): number {
  // each record: three cells, a formula counted twice, its characters; Main adds a row in 500
  const characters = shape.text + (shape.formulas ? FORMULA(99_999).length : 0);
  const perRecord = 3 + (shape.formulas ? 1 : 0) + characters / 200;
  return Math.floor((0.995 * MERGE_CELLS) / perRecord / 1.002);
}

function sideOf(shape: Shape, count: number, which: 'base' | 'main' | 'draft'): Entry[] {
  const mainChanges = (id: number): boolean => (shape.wide ? id % 2 === 0 : id % 7 === 0);
  const draftChanges = (id: number): boolean => (shape.wide ? id % 2 === 0 : id % 11 === 0);
  const out: Entry[] = [];
  for (let id = 1; id <= count; id++) {
    // the draft deletes a record in 900, never one Main changed
    if (which === 'draft' && id % 900 === 451 && !mainChanges(id)) continue;
    out.push({
      id,
      text: textOf(id, which === 'draft' && draftChanges(id) ? 'd' : 'r', shape.text),
      value: which === 'main' && mainChanges(id) ? id * 3 + 1 : id,
    });
    if (which === 'main' && id % 500 === 0)
      out.push({ id: -id, text: textOf(id, 'm', shape.text), value: 7 });
    if (which === 'draft' && id % 700 === 350)
      out.push({ id: -id, text: textOf(id, 'n', shape.text), value: 9 });
  }
  return out;
}

const escaped = (text: string): string => text.replaceAll('&', '&amp;').replaceAll('<', '&lt;');

function sheetOf(shape: Shape, records: Entry[]): string {
  const rows = records.map((entry, i) => {
    const r = i + 1;
    const c = shape.formulas
      ? `<c r="C${r}"><f>${FORMULA(r)}</f><v>${entry.value * 2 + entry.text.length}</v></c>`
      : `<c r="C${r}"><v>${entry.value * 2}</v></c>`;
    return `<row r="${r}"><c r="A${r}" t="inlineStr"><is><t>${escaped(entry.text)}</t></is></c><c r="B${r}"><v>${entry.value}</v></c>${c}</row>`;
  });
  return worksheet(`<sheetData>${rows.join('')}</sheetData>`);
}

/**
 * The last sheet's own relationship (a link): a part the patch writer does
 * not bring with a sheet the draft added, so the rebuild writes the workbook.
 */
const linkRels = (sheets: number) => ({
  name: `xl/worksheets/_rels/sheet${sheets}.xml.rels`,
  content: `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rIdLink" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink" Target="https://example.com/" TargetMode="External"/></Relationships>`,
});

/** The workbook of these sheets, named by `sheetName`; `linked`: its last sheet with a link relationship. */
function workbookOf(sheets: string[], linked = false): Buffer {
  return zip(
    [...workbookParts(sheets), ...(linked ? [linkRels(sheets.length)] : [])].map((part) =>
      part.name === 'xl/workbook.xml'
        ? {
            name: part.name,
            content: String(part.content).replace(
              /name="S(\d+)"/g,
              (_, n: string) => `name="${sheetName(Number(n) - 1)}"`,
            ),
          }
        : part,
    ),
  );
}

function filesOf(shape: Shape): MergeInput {
  const count = recordsFor(shape);
  const sheet = (which: 'base' | 'main' | 'draft'): string =>
    sheetOf(shape, sideOf(shape, count, which));
  const extra = shape.rebuild
    ? [worksheet('<sheetData><row r="1"><c r="A1"><v>42</v></c></row></sheetData>')]
    : [];
  return {
    base: workbookOf([sheet('base')]),
    main: workbookOf([sheet('main')]),
    branch: workbookOf([sheet('draft'), ...extra], shape.rebuild),
  };
}

/** The models, checked to sit within 2% under the budget, as `loadWorkbooks` holds them. */
async function atBudget(files: MergeInput): Promise<Loaded<WorkbookModel>> {
  const loaded = await loadWorkbooks(files);
  checkMergeBudget(loaded.models, DEFAULT_LIMITS);
  const largest = Math.max(...loaded.models.map((model) => mergeCount(mergeSize(model))));
  if (largest < 0.98 * MERGE_CELLS)
    throw new Error(`the case counts ${largest}, not just under the budget of ${MERGE_CELLS}`);
  return loaded;
}

const describe = (shape: Shape): string => {
  const cells = shape.formulas
    ? 'a text, a number and a formula reading both'
    : 'a text and two numbers';
  const changes = shape.wide
    ? 'Main changes every other number and the draft every other text'
    : 'Main changes every 7th number and the draft every 11th text';
  return `one sheet at the merge budget (${MERGE_CELLS.toLocaleString('en-US')}, each formula counted twice and every 200 characters as one more), a row each of ${cells}, ${shape.text} characters of text; ${changes}, Main inserts a row in 500, the draft inserts one in 700 and deletes one in 900${shape.rebuild ? ', and adds a sheet (so the whole workbook is written again)' : ''}`;
};

const shapeCase = (shape: Shape) =>
  operationCase({
    operation: `three-way merge at the merge budget: ${shape.rebuild ? 'rebuild' : 'patch'} writer, read back, self-check`,
    what: describe(shape),
    prepare: async (): Promise<MergeInput> => filesOf(shape),
    load: atBudget,
    run: (input: Loaded<WorkbookModel>) =>
      mergeWorkbooks(input, shape.rebuild ? 'rebuild' : 'patch'),
  });

export const CASES: OperationCases = {
  'merge-budget-short-text': shapeCase({ text: 12, formulas: false, wide: false, rebuild: false }),
  'merge-budget-long-text': shapeCase({ text: 200, formulas: false, wide: false, rebuild: false }),
  'merge-budget-formulas': shapeCase({ text: 200, formulas: true, wide: false, rebuild: false }),
  'merge-budget-wide': shapeCase({ text: 60, formulas: true, wide: true, rebuild: false }),
  'merge-budget-rebuild': shapeCase({ text: 60, formulas: true, wide: true, rebuild: true }),
};
