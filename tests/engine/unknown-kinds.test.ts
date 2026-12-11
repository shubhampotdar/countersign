/**
 * An edit's kind and a conflict's choice the engine does not know are refused,
 * at every public entry point that takes them, before anything is written (the
 * tenth review, minor 2). Before, an edit of kind `insertRows` wrote the sheet
 * back empty (p/t23), an edit with no `addr` failed with a TypeError, and a
 * choice no conflict offers fell to whichever branch its dispatch tested last.
 */
import { describe, expect, it } from 'vitest';
import { applyEdits, applyEditsDetailed, type CellEdit } from '../../src/engine/xlsx/write';
import { checkCellEdit } from '../../src/engine/xlsx/edits';
import { xlsxEngine } from '../../src/engine/xlsx/engine';
import { docxEngine } from '../../src/engine/docx/engine';
import { InvalidEditError } from '../../src/engine/common/errors';
import { documentParts, oneSheet } from './builders/packages';
import { buildZip } from './builders/zip';

const SHEET =
  '<sheetData><row r="1"><c r="A1"><v>1</v></c><c r="B1"><f>A1*2</f><v>2</v></c></row><row r="2"><c r="A2"><v>3</v></c></row></sheetData>';
const book = (a1: number): Buffer =>
  buildZip(
    oneSheet(
      `<sheetData><row r="1"><c r="A1"><v>${a1}</v></c></row><row r="2"><c r="A2"><v>3</v></c></row></sheetData>`,
    ),
  );
const doc = (text: string): Buffer =>
  buildZip(documentParts(`<w:p><w:r><w:t>${text}</w:t></w:r></w:p>`));

/** Edits no dispatch knows, or that lack what their kind needs, as they arrive from JSON. */
const UNKNOWN: Array<[string, unknown]> = [
  ['a kind the engine does not know (p/t23)', { kind: 'insertRows', sheet: 'S1', at: 2, count: 1 }],
  ['no kind', { sheet: 'S1', addr: 'A1', input: '5' }],
  ['a kind that is not text', { kind: 3, sheet: 'S1', row: 2 }],
  ['a kind from the object’s prototype', { kind: 'toString', sheet: 'S1', row: 2 }],
  ['a typed value with no address', { kind: 'set', sheet: 'S1', input: '5' }],
  ['a typed value that is not text', { kind: 'set', sheet: 'S1', addr: 'A1', input: 5 }],
  ['a row edit with no row', { kind: 'insertRow', sheet: 'S1' }],
  ['a row edit whose row is text', { kind: 'deleteRow', sheet: 'S1', row: '2' }],
  ['no sheet', { kind: 'deleteRow', row: 2 }],
  ['not an object', 'insertRow'],
  ['null', null],
];

describe('an edit the engine does not know is refused, and nothing is written', () => {
  it.each(UNKNOWN)('%s', async (_, edit) => {
    const file = buildZip(oneSheet(SHEET));
    const before = Buffer.from(file);
    const edits = [{ kind: 'set', sheet: 'S1', addr: 'A2', input: '9' }, edit] as CellEdit[];
    expect(() => checkCellEdit(edit as CellEdit)).toThrow(InvalidEditError);
    await expect(applyEditsDetailed(file, edits)).rejects.toThrow(InvalidEditError);
    await expect(applyEdits(file, edits)).rejects.toThrow(InvalidEditError);
    // the known edit before it was not applied either, and the file handed in is as it was
    expect(file.equals(before)).toBe(true);
  });

  it('the refusal names the kind and the kinds there are', () => {
    expect(() => checkCellEdit({ kind: 'insertRows' } as unknown as CellEdit)).toThrow(
      /kind "insertRows" is not one the engine knows \(set, insertRow, deleteRow\); nothing was written/,
    );
  });

  it('the known kinds still apply', async () => {
    const out = await applyEditsDetailed(buildZip(oneSheet(SHEET)), [
      { kind: 'insertRow', sheet: 'S1', row: 2 },
      { kind: 'set', sheet: 'S1', addr: 'A1', input: '5' },
    ]);
    const model = await xlsxEngine.parse(out.buffer);
    expect(model.sheets[0].cells['1:2']).toMatchObject({ value: 10 });
    expect(model.sheets[0].cells['3:1']).toMatchObject({ value: 3 });
  });
});

describe('a choice no conflict offers is refused, and nothing is merged', () => {
  it('workbooks: a choice outside the conflict’s own, and typed text where it takes none', async () => {
    const files = [book(1), book(2), book(3)];
    const copies = files.map((file) => Buffer.from(file));
    const [base, main, draft] = await Promise.all(files.map((file) => xlsxEngine.parse(file)));
    const { conflicts } = xlsxEngine.merge(base, main, draft, {});
    expect(conflicts).toHaveLength(1);
    const id = conflicts[0].id;
    for (const choice of ['theirs', 'draft', 'delete', '', 'MAIN'])
      expect(() => xlsxEngine.merge(base, main, draft, { [id]: choice })).toThrow(
        new RegExp(`The decision "${choice}" for the conflict .* is not one of its choices`),
      );
    // each choice it offers still decides it
    for (const choice of ['main', 'branch', 'base', 'custom:7'])
      expect(xlsxEngine.merge(base, main, draft, { [id]: choice }).conflicts[0].resolution).toBe(
        choice,
      );
    expect(files.every((file, i) => file.equals(copies[i]))).toBe(true);
  });

  it('documents: the same', async () => {
    const files = [
      doc('The term is one year.'),
      doc('The term is two years.'),
      doc('The term is three years.'),
    ];
    const [base, main, draft] = await Promise.all(files.map((file) => docxEngine.parse(file)));
    const { conflicts } = docxEngine.merge(base, main, draft, {});
    expect(conflicts.length).toBeGreaterThan(0);
    const conflict = conflicts[0];
    expect(() => docxEngine.merge(base, main, draft, { [conflict.id]: 'theirs' })).toThrow(
      InvalidEditError,
    );
    for (const option of conflict.options)
      expect(
        docxEngine.merge(base, main, draft, { [conflict.id]: option.key }).conflicts[0].resolution,
      ).toBe(option.key);
    if (!conflict.allowCustom)
      expect(() => docxEngine.merge(base, main, draft, { [conflict.id]: 'custom:x' })).toThrow(
        InvalidEditError,
      );
  });
});
