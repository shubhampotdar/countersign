/**
 * The engine's laws, over generated edits (fast-check), for workbooks and
 * documents alike:
 *
 *  1. A version compared with itself shows no change.
 *  2. A draft merged into a Main that did not change is the draft, with no conflict.
 *  3. Without conflicts, Main's and the draft's places can be swapped: the merge is the same.
 *  4. What a merge writes reads back as the merge's model.
 *  5. The patch writer changes only what it planned: every part and every
 *     sheet the change does not reach is Main's, byte for byte.
 *
 * The workbooks are real files; the edits are what a person makes (a value
 * typed, a row or column inserted or deleted, a sheet deleted, a paragraph
 * reworded, inserted or deleted).
 */
import { readFileSync } from 'node:fs';
import { join } from 'node:path';
import * as fc from 'fast-check';
import JSZip from 'jszip';
import { describe, expect, it } from 'vitest';
import type { DocDiff } from '../../src/engine/docx/diff';
import { diffDocs } from '../../src/engine/docx/diff';
import { docxEngine } from '../../src/engine/docx/engine';
import { parseDocx } from '../../src/engine/docx/parse';
import { applyParagraphEdits, type ParagraphEdit } from '../../src/engine/docx/write';
import { DEFAULT_LIMITS } from '../../src/engine/common/limits';
import { diffWorkbooks, type WorkbookDiff } from '../../src/engine/xlsx/diff';
import { xlsxEngine } from '../../src/engine/xlsx/engine';
import { mergeWorkbooks } from '../../src/engine/xlsx/merge';
import { openPackage } from '../../src/engine/xlsx/package';
import { parseXlsx, readWorkbook } from '../../src/engine/xlsx/parse';
import { cutByRowEdit, spanRanges } from '../../src/engine/xlsx/spans';
import { tablesOf } from '../../src/engine/xlsx/tables';
import type { SheetModel, WorkbookModel } from '../../src/engine/xlsx/types';
import { parseA1, parseRange } from '../../src/engine/xlsx/a1';
import { coveredByMerge, insideSpan } from '../../src/engine/xlsx/edits';
import { applyEditsDetailed, type CellEdit } from '../../src/engine/xlsx/write';
import { must } from '../helpers';
import { applyEdit, type Edit } from './builders/edits';
import { documentParts } from './builders/packages';
import { buildZip } from './builders/zip';

const RUNS = { numRuns: 12 };
const real = (name: string): Buffer => readFileSync(join(__dirname, '../fixtures/real/xlsx', name));
const WORKBOOKS = ['xlookup.xlsx', 'simple-monthly-budget.xlsx', 'Tables.xlsx'];

/** What a person would call a change: anything but values Excel recalculates. */
function workbookEdits(diff: WorkbookDiff): string[] {
  const out: string[] = [];
  for (const sheet of diff.sheets) {
    const name = sheet.newName ?? sheet.oldName ?? '';
    if (['added', 'removed', 'renamed'].includes(sheet.status))
      out.push(`${name}: ${sheet.status}`);
    for (const change of sheet.changes)
      if (change.type !== 'recalc')
        out.push(
          `${name}!${change.newR ?? change.oldR}:${change.newC ?? change.oldC} ${change.type}`,
        );
    for (const structural of sheet.structural) out.push(`${name}: ${structural.kind}`);
  }
  for (const [key, value] of Object.entries(diff))
    if (
      !['sheets', 'counts', 'summary', 'notices', 'notRecalculated', 'alsoDifferent'].includes(
        key,
      ) &&
      Array.isArray(value)
    )
      for (const item of value as Array<{ kind: string; label: string }>)
        out.push(`${item.kind} ${item.label}`);
  for (const what of diff.alsoDifferent ?? []) out.push(`also different: ${what}`);
  return out;
}

/**
 * The edits but column widths. An empty column inserted beside another empty one is placed
 * by content alignment on either side of it, so the merge and a model edit may put a width
 * on different empty columns; the files the writer makes keep Main's own (law 4 holds them).
 */
const inCells = (edits: string[]): string[] =>
  edits.filter((edit) => !edit.startsWith('also different: column widths'));

function documentEdits(diff: DocDiff): string[] {
  const out = diff.blocks
    .filter((block) => block.status !== 'same')
    .map((block) => `block ${block.status}`);
  for (const item of [...(diff.headersFooters ?? []), ...(diff.notes ?? [])])
    out.push(`${item.kind} ${item.label}`);
  return out;
}

/** A model edit within the workbook's extent. */
/** Whether a row or column insert or delete cuts an array formula or data table of the sheet. */
function cutsSpan(sheet: SheetModel, edit: Edit): boolean {
  if (edit.kind !== 'insert' && edit.kind !== 'delete') return false;
  return spanRanges(sheet).some(({ ref }) => {
    const box = parseRange(ref);
    const [first, last] = edit.axis === 'row' ? [box.r1, box.r2] : [box.c1, box.c2];
    if (last <= first) return false;
    return edit.kind === 'delete'
      ? edit.at >= first && edit.at <= last
      : edit.at > first && edit.at <= last;
  });
}

function modelEdit(model: WorkbookModel): fc.Arbitrary<Edit> {
  const sheet = fc.nat(model.sheets.length - 1);
  return sheet.chain((index) => {
    const one = model.sheets[index];
    const r = fc.integer({ min: 1, max: Math.max(1, Math.min(one.rowCount, 60)) });
    const c = fc.integer({ min: 1, max: Math.max(1, Math.min(one.colCount, 12)) });
    return fc
      .oneof(
        fc.record({
          kind: fc.constant('value' as const),
          sheet: fc.constant(index),
          r,
          c,
          value: fc.integer({ min: -999, max: 999 }),
        }),
        fc.record({
          kind: fc.constantFrom('insert' as const, 'delete' as const),
          axis: fc.constant('row' as const),
          sheet: fc.constant(index),
          at: r,
        }),
        fc.record({
          kind: fc.constantFrom('insert' as const, 'delete' as const),
          axis: fc.constant('col' as const),
          sheet: fc.constant(index),
          at: c,
        }),
        ...(model.sheets.length > 1
          ? [fc.constant<Edit>({ kind: 'deleteSheet', sheet: index })]
          : []),
        // a row or column edit that cuts an array formula is a conflict in a merge (array-cut.test.ts)
      )
      .filter((edit) => !cutsSpan(one, edit));
  });
}

/** A value typed over a cell, which never moves anything. */
function valueEdit(model: WorkbookModel): fc.Arbitrary<Edit> {
  return fc.nat(model.sheets.length - 1).chain((index) => {
    const one = model.sheets[index];
    return fc.record({
      kind: fc.constant('value' as const),
      sheet: fc.constant(index),
      r: fc.integer({ min: 1, max: Math.max(1, Math.min(one.rowCount, 40)) }),
      c: fc.integer({ min: 1, max: Math.max(1, Math.min(one.colCount, 8)) }),
      value: fc.integer({ min: -999, max: 999 }),
    });
  });
}

/** An edit made in the app on the file itself. */
/** The header cells of a file's tables, as sheet!r:c: typing a new name there is refused (table-header.test.ts). */
function tableHeaders(file: Buffer): Set<string> {
  const out = new Set<string>();
  for (const [sheet, tables] of tablesOf(readWorkbook(file, DEFAULT_LIMITS), DEFAULT_LIMITS))
    for (const table of tables)
      if (table.headerRow !== null)
        table.columns.forEach((_, i) =>
          out.add(`${sheet}!${table.headerRow}:${table.firstCol + i}`),
        );
  return out;
}

function fileEdit(
  model: WorkbookModel,
  kinds: Array<CellEdit['kind']>,
  headers: ReadonlySet<string> = new Set(),
): fc.Arbitrary<CellEdit> {
  return fc.constantFrom(...model.sheets).chain((one) => {
    const spans = spanRanges(one);
    const row = fc.integer({ min: 1, max: Math.max(1, Math.min(one.rowCount + 1, 60)) });
    const col = fc.constantFrom('A', 'B', 'C', 'D');
    const options: Array<fc.Arbitrary<CellEdit>> = [];
    if (kinds.includes('set'))
      options.push(
        fc
          .tuple(col, row, fc.integer({ min: -999, max: 999 }))
          .map(([c, r, n]): CellEdit => ({
            kind: 'set',
            sheet: one.name,
            addr: `${c}${r}`,
            input: String(n),
          }))
          // a cell a merged range covers is refused (its own test is in merge-covered.test.ts),
          // and one of an array formula, a spill or a data table of more than one cell (spills.test.ts)
          .filter((edit) => {
            const at = parseA1((edit as { addr: string }).addr);
            return (
              !coveredByMerge(edit, at, one.merges) &&
              !insideSpan(edit, at, spans) &&
              !headers.has(`${one.name}!${at.r}:${at.c}`)
            );
          }),
      );
    if (kinds.includes('insertRow'))
      options.push(
        row
          // a row edit that cuts an array formula is refused (array-cut.test.ts)
          .filter((r) => !cutByRowEdit(one, 'insertRow', r))
          .map((r): CellEdit => ({ kind: 'insertRow', sheet: one.name, row: r })),
      );
    if (kinds.includes('deleteRow'))
      options.push(
        row
          .filter((r) => !cutByRowEdit(one, 'deleteRow', r))
          .map((r): CellEdit => ({ kind: 'deleteRow', sheet: one.name, row: r })),
      );
    return fc.oneof(...options);
  });
}

async function entries(buffer: Buffer): Promise<Map<string, Buffer>> {
  const zip = await JSZip.loadAsync(buffer);
  const out = new Map<string, Buffer>();
  for (const file of Object.values(zip.files))
    if (!file.dir) out.set(file.name, await file.async('nodebuffer'));
  return out;
}

/**
 * The merge for laws 2 and 3, which compare models by `workbookEdits`: that leaves out every value
 * Excel recalculates (and the cells marked not recalculated), so the recalculation the engine runs
 * after merging is not run here. It was more than half of each merge on Tables.xlsx (12 sheets),
 * and laws 2 and 3 there ran near their time.
 */
const mergeUnrecalculated = (base: WorkbookModel, main: WorkbookModel, draft: WorkbookModel) =>
  mergeWorkbooks(base, main, draft, {}, { recalc: false });

/** Parts a write may touch whatever it changes: the recalc flag, the strings, the calculation chain. */
const BOOKKEEPING =
  /^(xl\/workbook\.xml|xl\/sharedStrings\.xml|xl\/calcChain\.xml|\[Content_Types\]\.xml|xl\/_rels\/workbook\.xml\.rels|docProps\/.*)$/;

describe.each(WORKBOOKS)('the laws on %s', (name) => {
  const file = real(name);
  const loaded = parseXlsx(file);
  // read once for the file, not once for each generator that needs it
  let tableHeaderCells: Set<string> | undefined;
  const headers = () => (tableHeaderCells ??= tableHeaders(file));

  it('1. a workbook compared with itself, edited or not, shows no change', async () => {
    const model = await loaded;
    fc.assert(
      fc.property(fc.option(modelEdit(model), { nil: undefined }), (edit) => {
        const version = edit ? applyEdit(model, edit) : model;
        expect(workbookEdits(diffWorkbooks(version, version))).toEqual([]);
      }),
      RUNS,
    );
  });

  it('2. a draft merged into an unchanged Main is the draft, with no conflict', async () => {
    const model = await loaded;
    fc.assert(
      fc.property(modelEdit(model), (edit) => {
        const draft = applyEdit(model, edit);
        const merged = mergeUnrecalculated(model, model, draft);
        expect(merged.conflicts).toEqual([]);
        expect(inCells(workbookEdits(diffWorkbooks(draft, merged.model)))).toEqual([]);
      }),
      RUNS,
    );
  });

  it('3. without conflicts, swapping Main and the draft gives the same merge', async () => {
    const model = await loaded;
    fc.assert(
      fc.property(valueEdit(model), modelEdit(model), (mainEdit, draftEdit) => {
        const main = applyEdit(model, mainEdit);
        const draft = applyEdit(model, draftEdit);
        const one = mergeUnrecalculated(model, main, draft);
        fc.pre(!one.conflicts.length);
        const other = mergeUnrecalculated(model, draft, main);
        fc.pre(!other.conflicts.length);
        expect(inCells(workbookEdits(diffWorkbooks(one.model, other.model)))).toEqual([]);
      }),
      RUNS,
    );
  });

  it('4. what a merge writes reads back as the merge’s model', async () => {
    const model = await loaded;
    await fc.assert(
      fc.asyncProperty(
        fileEdit(model, ['set', 'insertRow', 'deleteRow'], headers()),
        fileEdit(model, ['set'], headers()),
        async (mainEdit, draftEdit) => {
          const [mainFile, draftFile] = await Promise.all(
            [mainEdit, draftEdit].map(
              async (edit) => (await applyEditsDetailed(file, [edit])).buffer,
            ),
          );
          const [main, draft] = await Promise.all([parseXlsx(mainFile), parseXlsx(draftFile)]);
          const merged = xlsxEngine.merge(model, main, draft, {});
          fc.pre(!merged.conflicts.length);
          const out = await merged.write({ base: file, main: mainFile, branch: draftFile });
          expect(workbookEdits(diffWorkbooks(merged.model, await parseXlsx(out.buffer)))).toEqual(
            [],
          );
        },
      ),
      { numRuns: 6 },
    );
  }, 120_000);

  it('5. a value typed changes only its sheet, the sheets it feeds, and the workbook’s bookkeeping', async () => {
    const model = await loaded;
    const pkg = must(await openPackage(file, DEFAULT_LIMITS), 'a package');
    const pathOf = new Map([...pkg.sheetPaths].map(([sheet, path]) => [path, sheet]));
    const before = await entries(file);
    await fc.assert(
      fc.asyncProperty(fileEdit(model, ['set'], headers()), async (edit) => {
        const out = await applyEditsDetailed(file, [edit]);
        fc.pre(out.writer === 'patch');
        // the sheet typed into is planned even when the value typed is the one it had
        const changedSheets = new Set([edit.sheet]);
        for (const sheetName of diffWorkbooks(model, await parseXlsx(out.buffer))
          .sheets.filter((sheet) => sheet.status !== 'unchanged')
          .map((sheet) => sheet.oldName))
          if (sheetName) changedSheets.add(sheetName);
        const after = await entries(out.buffer);
        for (const [part, bytes] of before) {
          const sheet = pathOf.get(part);
          if (sheet !== undefined ? changedSheets.has(sheet) : BOOKKEEPING.test(part)) continue;
          expect({ part, same: after.get(part)?.equals(bytes) }).toEqual({ part, same: true });
        }
      }),
      { numRuns: 8 },
    );
  }, 120_000);

  it('5. a merge on the patch writer changes only the sheets the draft’s changes reach, and the bookkeeping', async () => {
    const model = await loaded;
    const pkg = must(await openPackage(file, DEFAULT_LIMITS), 'a package');
    const pathOf = new Map([...pkg.sheetPaths].map(([sheet, path]) => [path, sheet]));
    await fc.assert(
      fc.asyncProperty(
        fileEdit(model, ['set'], headers()),
        fileEdit(model, ['set'], headers()),
        async (mainEdit, draftEdit) => {
          const [mainFile, draftFile] = await Promise.all(
            [mainEdit, draftEdit].map(
              async (edit) => (await applyEditsDetailed(file, [edit])).buffer,
            ),
          );
          const main = await parseXlsx(mainFile);
          const merged = xlsxEngine.merge(model, main, await parseXlsx(draftFile), {});
          fc.pre(!merged.conflicts.length);
          const out = await merged.write({ base: file, main: mainFile, branch: draftFile });
          fc.pre(out.writer === 'patch');
          // the sheet the draft typed into, and every sheet whose cells differ from Main's
          const changedSheets = new Set([draftEdit.sheet]);
          for (const sheet of diffWorkbooks(main, await parseXlsx(out.buffer)).sheets)
            if (sheet.status !== 'unchanged' && sheet.oldName) changedSheets.add(sheet.oldName);
          const before = await entries(mainFile);
          const after = await entries(out.buffer);
          for (const [part, bytes] of before) {
            const sheet = pathOf.get(part);
            if (sheet !== undefined ? changedSheets.has(sheet) : BOOKKEEPING.test(part)) continue;
            expect({ part, same: after.get(part)?.equals(bytes) }).toEqual({ part, same: true });
          }
          expect([...after.keys()].filter((part) => !before.has(part))).toEqual([]);
        },
      ),
      { numRuns: 8 },
    );
  }, 120_000);
});

// ---------------------------------------------------------------------------
// Documents

const WORDS = ['rent', 'term', 'notice', 'party', 'tenant', 'landlord', 'deposit', 'repair'];
const paragraph = (text: string): string =>
  `<w:p><w:r><w:t xml:space="preserve">${text}</w:t></w:r></w:p>`;
const baseTexts = Array.from(
  { length: 12 },
  (_, i) => `${i + 1}. The ${WORDS[i % WORDS.length]} clause, as agreed.`,
);
const baseDoc = buildZip(documentParts(baseTexts.map(paragraph).join('')));

/** Edits to distinct paragraphs; `moves` adds insertions and deletions to rewording. */
function paragraphEdits(moves: boolean): fc.Arbitrary<ParagraphEdit[]> {
  const op = moves
    ? fc.constantFrom('replace' as const, 'insertAfter' as const, 'delete' as const)
    : fc.constant('replace' as const);
  return fc
    .uniqueArray(fc.nat(baseTexts.length - 1), { minLength: 1, maxLength: 4 })
    .chain((indices) =>
      fc.tuple(
        ...indices.map((index) =>
          fc.tuple(op, fc.constantFrom(...WORDS)).map(([kind, word]): ParagraphEdit => ({
            index,
            op: kind,
            text:
              kind === 'insertAfter'
                ? `New ${word} clause.`
                : `${index + 1}. The ${word} clause, as changed.`,
          })),
        ),
      ),
    );
}

const texts = async (bytes: Buffer): Promise<string[]> =>
  (await parseDocx(bytes)).blocks.map((block) => block.text);

describe('the laws on documents', () => {
  const loaded = parseDocx(baseDoc);

  it('1. a document compared with itself, edited or not, shows no change', async () => {
    await fc.assert(
      fc.asyncProperty(paragraphEdits(true), async (edits) => {
        const version = await parseDocx(await applyParagraphEdits(baseDoc, edits));
        expect(documentEdits(diffDocs(version, version))).toEqual([]);
      }),
      RUNS,
    );
  });

  it('2 and 4. a draft merged into an unchanged Main is the draft, and reads back as written', async () => {
    const base = await loaded;
    await fc.assert(
      fc.asyncProperty(paragraphEdits(true), async (edits) => {
        const draftFile = await applyParagraphEdits(baseDoc, edits);
        const draft = await parseDocx(draftFile);
        const merged = docxEngine.merge(base, base, draft, {});
        expect(merged.conflicts).toEqual([]);
        expect(merged.model.blocks.map((block) => block.text)).toEqual(
          draft.blocks.map((block) => block.text),
        );
        const out = await merged.write({ base: baseDoc, main: baseDoc, branch: draftFile });
        expect(await texts(out.buffer)).toEqual(merged.model.blocks.map((block) => block.text));
      }),
      RUNS,
    );
  });

  it('3. without conflicts, swapping Main and the draft gives the same merge', async () => {
    const base = await loaded;
    await fc.assert(
      fc.asyncProperty(
        paragraphEdits(false),
        paragraphEdits(false),
        async (mainEdits, draftEdits) => {
          const [main, draft] = await Promise.all(
            [mainEdits, draftEdits].map(async (edits) =>
              parseDocx(await applyParagraphEdits(baseDoc, edits)),
            ),
          );
          const one = docxEngine.merge(base, main, draft, {});
          const other = docxEngine.merge(base, draft, main, {});
          fc.pre(!one.conflicts.length && !other.conflicts.length);
          expect(one.model.blocks.map((block) => block.text)).toEqual(
            other.model.blocks.map((block) => block.text),
          );
        },
      ),
      RUNS,
    );
  });

  it('5. a merge changes only the document part: every other part is Main’s, byte for byte', async () => {
    const base = await loaded;
    const before = await entries(baseDoc);
    await fc.assert(
      fc.asyncProperty(paragraphEdits(true), async (edits) => {
        const draftFile = await applyParagraphEdits(baseDoc, edits);
        const merged = docxEngine.merge(base, base, await parseDocx(draftFile), {});
        const out = await merged.write({ base: baseDoc, main: baseDoc, branch: draftFile });
        const after = await entries(out.buffer);
        expect([...after.keys()].toSorted()).toEqual([...before.keys()].toSorted());
        for (const [part, bytes] of before)
          if (part !== 'word/document.xml')
            expect({ part, same: after.get(part)?.equals(bytes) }).toEqual({ part, same: true });
      }),
      RUNS,
    );
  });
});
