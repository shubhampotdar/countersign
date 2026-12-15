/**
 * One side replaced a row (deleted it and put its own in its place) and the
 * other side edited that row: a 'row-replace-edit' conflict, decided as the
 * draft's row, Main's row, or both (Main's first). Every option carries the
 * lines it writes, in the order it writes them, and the merged sheet holds
 * exactly those; the self-check accepts each decision. The options of the
 * other replace kinds carry their lines too, so the web draws every option
 * from its lines alone.
 */
import { describe, expect, it } from 'vitest';
import { docxEngine } from '../../src/engine/docx/engine';
import { parseDocx } from '../../src/engine/docx/parse';
import { xlsxEngine } from '../../src/engine/xlsx/engine';
import { lineSummary } from '../../src/engine/xlsx/conflicts';
import { parseXlsx } from '../../src/engine/xlsx/parse';
import { applyEditsDetailed } from '../../src/engine/xlsx/write';
import type { MergeConflict } from '../../src/engine/types';
import { makeXlsx } from '../helpers';
import { buildZip } from './builders/zip';
import { documentParts } from './builders/packages';

const START = [
  ['a', 1],
  ['b', 2],
  ['c', 3],
];

/** Row 2 replaced as a person does it in the app: deleted, a row inserted, typed into. */
const replaceRow = (base: Buffer) =>
  applyEditsDetailed(base, [
    { kind: 'deleteRow', sheet: 'S', row: 2 },
    { kind: 'insertRow', sheet: 'S', row: 2 },
    { kind: 'set', sheet: 'S', addr: 'A2', input: 'Draft wording' },
    { kind: 'set', sheet: 'S', addr: 'B2', input: '20' },
  ]).then((written) => written.buffer);

const editRow = (base: Buffer) =>
  applyEditsDetailed(base, [{ kind: 'set', sheet: 'S', addr: 'B2', input: '22' }]).then(
    (written) => written.buffer,
  );

const rowsOf = (sheet: Parameters<typeof lineSummary>[0]): string[] =>
  Array.from({ length: sheet.rowCount }, (_, i) => lineSummary(sheet, 'row', i + 1));

describe.each([
  ['the draft replaces, Main edits', 'branch'],
  ['Main replaces, the draft edits', 'main'],
] as const)('%s', async (_, replacer) => {
  const base = await makeXlsx({ S: START });
  const replaced = await replaceRow(base);
  const edited = await editRow(base);
  const files =
    replacer === 'branch'
      ? { base, main: edited, branch: replaced }
      : { base, main: replaced, branch: edited };
  const models = await Promise.all([
    parseXlsx(files.base),
    parseXlsx(files.main),
    parseXlsx(files.branch),
  ]);
  const replacementRow = 'Draft wording · 20';
  const editedRow = 'b · 22';
  const mainRow = replacer === 'main' ? replacementRow : editedRow;
  const draftRow = replacer === 'branch' ? replacementRow : editedRow;

  const conflict = (): MergeConflict => {
    const merged = xlsxEngine.merge(...models, {});
    expect(merged.conflicts.map((c) => c.kind)).toEqual(['row-replace-edit']);
    return merged.conflicts[0];
  };

  it('is one conflict, the replacing side’s option first, each with the lines it writes', () => {
    const found = conflict();
    expect(found.description).toBe(
      replacer === 'branch'
        ? 'The draft replaced this row; Main edited it.'
        : 'Main replaced this row; the draft edited it.',
    );
    expect(found.base?.text).toBe('b · 2');
    const options = found.options.map(({ key, label, lines }) => ({ key, label, lines }));
    const draft = { key: 'branch', label: 'Use the draft’s row', lines: [draftRow] };
    const main = { key: 'main', label: 'Use Main’s row', lines: [mainRow] };
    const both = { key: 'both', label: 'Keep both rows', lines: [mainRow, draftRow] };
    expect(options).toEqual(replacer === 'branch' ? [draft, main, both] : [main, draft, both]);
  });

  it.each(['branch', 'main', 'both'])(
    'decided %s: the sheet holds the option’s lines, in order, and checks clean',
    async (choice) => {
      const id = conflict().id;
      const option = conflict().options.find((o) => o.key === choice);
      const merged = xlsxEngine.merge(...models, { [id]: choice });
      expect(merged.unresolved).toEqual([]);
      expect(rowsOf(merged.model.sheets[0])).toEqual(['a · 1', ...(option?.lines ?? []), 'c · 3']);
      const written = await merged.write(files);
      const read = await parseXlsx(written.buffer);
      expect(rowsOf(read.sheets[0])).toEqual(['a · 1', ...(option?.lines ?? []), 'c · 3']);
      expect(merged.selfCheck(read).residue).toEqual([]);
    },
  );
});

describe('a row deleted (not replaced) against an edit', () => {
  it('stays a delete-or-keep conflict', async () => {
    const base = await makeXlsx({ S: START });
    const deleted = (await applyEditsDetailed(base, [{ kind: 'deleteRow', sheet: 'S', row: 2 }]))
      .buffer;
    const models = await Promise.all([base, await editRow(base), deleted].map((b) => parseXlsx(b)));
    const merged = xlsxEngine.merge(models[0], models[1], models[2], {});
    expect(merged.conflicts.map((c) => c.kind)).toEqual(['row-delete-edit']);
  });
});

const lineText = (version: MergeConflict['main']) =>
  version?.exists ? (version.text.split('\n') ?? []) : [];

const grid = (shift: number) => ({
  S: Array.from({ length: 4 }, (_, i) =>
    Array.from({ length: 4 }, (__, j) => (i === 2 ? -(i * 10 + j) * shift : i * 10 + j)),
  ),
});

const p = (text: string) => `<w:p><w:r><w:t>${text}</w:t></w:r></w:p>`;
const doc = (clause: string) =>
  buildZip(documentParts(p('1. Parties.') + p(clause) + p('3. Term.')));

describe('every option of a replace conflict carries its lines', () => {
  it('row-replace and col-replace', async () => {
    const [base, main, branch] = await Promise.all(
      [grid(0), grid(1), grid(2)].map(async (spec) => parseXlsx(await makeXlsx(spec))),
    );
    const merged = xlsxEngine.merge(base, main, branch, {});
    expect(merged.conflicts.map((c) => c.kind)).toEqual(['row-replace']);
    for (const found of merged.conflicts) {
      const byKey = Object.fromEntries(found.options.map((o) => [o.key, o.lines]));
      expect(byKey.main).toEqual(lineText(found.main));
      expect(byKey.branch).toEqual(lineText(found.branch));
    }
  });

  it('paragraph-replace', async () => {
    const [base, main, branch] = await Promise.all(
      [
        '2. Rent: the Tenant pays 1,000 euros each month.',
        '2. Payment: monthly instalments of EUR 1,100 are due on the first business day.',
        '2. Consideration: a yearly sum of 15,000 payable quarterly in advance.',
      ].map((clause) => parseDocx(doc(clause))),
    );
    const merged = docxEngine.merge(base, main, branch, {});
    expect(merged.conflicts.map((c) => c.kind)).toEqual(['paragraph-replace']);
    const byKey = Object.fromEntries(merged.conflicts[0].options.map((o) => [o.key, o.lines]));
    expect(byKey.main).toEqual([main.blocks[1].text]);
    expect(byKey.branch).toEqual([branch.blocks[1].text]);
  });
});
