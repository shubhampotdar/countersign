/**
 * Files saved by Excel and Word (and by LibreOffice and others), from Apache
 * POI's test data: tests/fixtures/real, listed with their checksums in its
 * manifest.json. Every file goes through the reader and every writer it can
 * pass through; each writer's output must be accepted, differ from the file
 * by the change asked for and nothing else, and carry every part the writer
 * had no reason to touch (charts, pivot caches, pictures, comments, embedded
 * files) byte for byte. Then a few answers read by hand from the XML.
 *
 * None of these was saved by a current Microsoft 365 desktop build, and none
 * is larger than 150 KB: they test fidelity, not scale.
 */
import { createHash } from 'node:crypto';
import { readFileSync } from 'node:fs';
import { join } from 'node:path';
import { inflateRawSync } from 'node:zlib';
import { describe, expect, it } from 'vitest';
import { DEFLATED, findDirectory, readEntries } from '../../src/engine/common/zip';
import { docxEngine } from '../../src/engine/docx/engine';
import { redlineDocx } from '../../src/engine/docx/redline';
import { applyParagraphEdits } from '../../src/engine/docx/write';
import { readStamp, stampPackage } from '../../src/engine/stamp';
import { dependents, posKey } from '../../src/engine/xlsx/deps';
import { toA1 } from '../../src/engine/xlsx/a1';
import { xlsxEngine } from '../../src/engine/xlsx/engine';
import type { WorkbookModel } from '../../src/engine/xlsx/types';
import { applyEditsDetailed } from '../../src/engine/xlsx/write';
import { DEFAULT_LIMITS } from '../../src/engine/common/limits';
import { readWorkbook } from '../../src/engine/xlsx/parse';
import { headerAt, tablesOf } from '../../src/engine/xlsx/tables';
import { newProblems } from './builders/valid';
import { isKind } from '../../src/engine/common/file-kinds';
import { FORMS, inForm } from './builders/strict';
import { formOfRelationships } from '../../src/engine/common/namespaces';

const DIR = join(__dirname, '../fixtures/real');

interface Listed {
  file: string;
  from: string;
  bytes: number;
  sha256: string;
  savedBy?: string;
  appVersion?: string;
}

const manifest = JSON.parse(readFileSync(join(DIR, 'manifest.json'), 'utf8')) as {
  files: Listed[];
};
// a macro workbook (.xlsm) is a workbook too: the same tests, and its macros kept
const workbooks = manifest.files.filter((listed) => isKind(listed.file, 'xlsx'));
const documents = manifest.files.filter((listed) => isKind(listed.file, 'docx'));

const read = (file: string): Buffer => readFileSync(join(DIR, file));

/** Every part of a package, as its content (not as compressed). */
function parts(bytes: Buffer): Map<string, Buffer> {
  const out = new Map<string, Buffer>();
  for (const entry of readEntries(bytes, findDirectory(bytes))) {
    const stored = bytes.subarray(entry.dataStart, entry.dataEnd);
    out.set(entry.name, entry.method === DEFLATED ? inflateRawSync(stored) : Buffer.from(stored));
  }
  return out;
}

/** The parts that differ between two packages: changed, `-` removed, `+` added. */
function changedParts(before: Buffer, after: Buffer): string[] {
  const was = parts(before);
  const is = parts(after);
  const out: string[] = [];
  for (const [name, content] of was) {
    const now = is.get(name);
    if (!now) out.push(`-${name}`);
    else if (!now.equals(content)) out.push(name);
  }
  for (const name of is.keys()) if (!was.has(name)) out.push(`+${name}`);
  return out.toSorted();
}

const part = (bytes: Buffer, name: string): string =>
  parts(bytes).get(name)?.toString('utf8') ?? '';

const SECRET = 'real-files test secret';
/** The form the stamp's relationship and properties were written in. */
function stampForm(stamped: Buffer): string {
  const rels = part(stamped, '_rels/.rels');
  const custom = part(stamped, 'docProps/custom.xml');
  const strict = rels.includes('purl.oclc.org/ooxml/officeDocument/relationships/customProperties');
  const transitional = rels.includes('officeDocument/2006/relationships/custom-properties');
  const properties = custom.includes('purl.oclc.org/ooxml/officeDocument/customProperties')
    ? 'strict'
    : 'transitional';
  return strict && !transitional && properties === 'strict'
    ? 'strict'
    : transitional && !strict && properties === 'transitional'
      ? 'transitional'
      : 'mixed';
}
const STAMP = {
  versionId: 3,
  fileId: 7,
  fileName: 'real.xlsx',
  label: 'Main version 3',
  sha256: 'ab'.repeat(32),
  downloadedAt: '2026-12-10',
};
/** What a stamp may write: the custom properties part, and its listing. */
const STAMP_PARTS = /^[+]?(docProps\/custom\.xml|\[Content_Types\]\.xml|_rels\/\.rels)$/;

const NO_WORKBOOK_CHANGE = {
  input: 0,
  formula: 0,
  recalc: 0,
  format: 0,
  hardcoded: 0,
  rowsInserted: 0,
  rowsDeleted: 0,
  colsInserted: 0,
  colsDeleted: 0,
  rowsAdded: 0,
  colsAdded: 0,
  formulaOnly: 0,
  linesInserted: 0,
  linesDeleted: 0,
  edits: 0,
  sheetsAdded: 0,
  sheetsRemoved: 0,
  sheetsRenamed: 0,
  sheetsChanged: 0,
  items: 0,
  alsoDifferent: 0,
  changes: 0,
};
const NO_DOCUMENT_CHANGE = {
  modified: 0,
  inserted: 0,
  deleted: 0,
  moved: 0,
  wordsAdded: 0,
  wordsRemoved: 0,
  items: 0,
  alsoDifferent: 0,
  changes: 0,
};

describe('the set itself', () => {
  it.each(manifest.files.map((listed) => [listed.file, listed]))(
    '%s has the bytes the manifest lists',
    (file, listed) => {
      const bytes = read(file);
      expect(bytes.length).toBe(listed.bytes);
      expect(createHash('sha256').update(bytes).digest('hex')).toBe(listed.sha256);
    },
  );

  it('holds the parts the writers must carry untouched', () => {
    const names = manifest.files.flatMap((listed) => [...parts(read(listed.file)).keys()]);
    for (const kind of [/charts\//, /pivotCache/, /media\//, /comments/, /embeddings\//])
      expect(
        names.some((name) => kind.test(name)),
        String(kind),
      ).toBe(true);
  });
});

/**
 * An input cell of the workbook that no formula reads, and what to type there:
 * the edit's effect is then that cell alone.
 */
function cellToType(
  model: WorkbookModel,
  file: Buffer,
): { sheet: string; addr: string; input: string } | null {
  const fed = dependents(model);
  // a table's header names its column: typing a new name there is refused (table-header.test.ts)
  const tables = tablesOf(readWorkbook(file, DEFAULT_LIMITS), DEFAULT_LIMITS);
  for (const sheet of model.sheets)
    for (const cell of Object.values(sheet.cells)) {
      if (cell.formula || fed.has(posKey({ sheet: sheet.name, r: cell.r, c: cell.c }))) continue;
      if (headerAt(tables.get(sheet.name), cell.r, cell.c)) continue;
      const input =
        typeof cell.value === 'number'
          ? String(cell.value + 1)
          : typeof cell.value === 'string' && cell.value.trim() && !cell.value.startsWith('=')
            ? `${cell.value} (edited)`
            : null;
      if (input !== null) return { sheet: sheet.name, addr: toA1(cell.r, cell.c), input };
    }
  return null;
}

// every file in both forms of Open XML: as saved, and converted to Strict (the fifteenth review, must 2)
describe.each(FORMS.flatMap((form) => workbooks.map((listed) => [listed.file, form] as const)))(
  '%s (%s)',
  (file, form) => {
    const bytes = inForm(form, read(file));

    it('is read, and reads the same twice', async () => {
      const model = await xlsxEngine.parse(bytes);
      expect(model.sheets.length).toBeGreaterThan(0);
      const again = await xlsxEngine.parse(inForm(form, read(file)));
      expect(xlsxEngine.diff(model, again).counts).toEqual(NO_WORKBOOK_CHANGE);
    });

    it('is stamped without any other change', async () => {
      const stamped = await stampPackage(bytes, STAMP, { secret: SECRET });
      expect((await readStamp(stamped, { secret: SECRET }))?.verified).toBe(true);
      expect(newProblems(stamped, [bytes])).toEqual([]);
      const diff = xlsxEngine.diff(await xlsxEngine.parse(bytes), await xlsxEngine.parse(stamped));
      expect(diff.counts).toEqual(NO_WORKBOOK_CHANGE);
      expect(changedParts(bytes, stamped).filter((name) => !STAMP_PARTS.test(name))).toEqual([]);
      // written in the package's own form
      expect(stampForm(stamped)).toBe(formOfRelationships(part(bytes, '_rels/.rels')));
    });

    it('takes one typed cell through the patch writer, and changes that cell alone', async () => {
      const model = await xlsxEngine.parse(bytes);
      const target = cellToType(model, bytes);
      // WithDrawing.xlsx holds no cells, and every cell of StructuredReferences.xlsx is read by a
      // formula: there, a cell is typed into the column after the first sheet's last, which adds it
      // (and the first row, on a sheet with none)
      const first = model.sheets[0];
      const edit = target ?? {
        sheet: first.name,
        addr: toA1(1, first.colCount + 1),
        input: 'typed',
      };
      const out = await applyEditsDetailed(bytes, [{ kind: 'set', ...edit }]);
      expect(out.writer).toBe('patch');
      expect(newProblems(out.buffer, [bytes], out.notices)).toEqual([]);
      const after = await xlsxEngine.parse(out.buffer);
      const expected = target
        ? { ...NO_WORKBOOK_CHANGE, input: 1, edits: 1, sheetsChanged: 1, changes: 1 }
        : {
            ...NO_WORKBOOK_CHANGE,
            // a column past the end of the data, holding the cell: added at the end (the tenth review, must 5)
            rowsAdded: first.rowCount ? 0 : 1,
            colsAdded: 1,
            linesInserted: first.rowCount ? 1 : 2,
            edits: expect.any(Number),
            sheetsChanged: 1,
            // the row and the column the cell is in, and the cell, if it is listed apart
            changes: expect.any(Number),
          };
      expect(xlsxEngine.diff(model, after).counts).toEqual(expected);
      const sheet = after.sheets.find((candidate) => candidate.name === edit.sheet);
      expect(
        Object.values(sheet?.cells ?? {}).some(
          (cell) => cell.text === edit.input || String(cell.value) === edit.input,
        ),
      ).toBe(true);
      // the sheet, and what a patch rewrites with it: the strings, the workbook
      // (set to recalculate on open), and the calculation chain it drops
      const allowed =
        /^([-+]?xl\/worksheets\/sheet\d+\.xml|xl\/sharedStrings\.xml|xl\/workbook\.xml|\[Content_Types\]\.xml|xl\/_rels\/workbook\.xml\.rels|-xl\/calcChain\.xml)$/;
      const changed = changedParts(bytes, out.buffer);
      expect(changed.filter((name) => !allowed.test(name))).toEqual([]);
      expect(changed.filter((name) => name.includes('worksheets/'))).toHaveLength(1);
    });

    it('merges with itself into the same workbook, every part as it was', async () => {
      const model = await xlsxEngine.parse(bytes);
      const merged = xlsxEngine.merge(model, model, model, {});
      expect(merged.conflicts).toEqual([]);
      const out = await merged.write({ base: bytes, main: bytes, branch: bytes });
      expect(out.writer).toBe('patch');
      expect(newProblems(out.buffer, [bytes], out.notices)).toEqual([]);
      const back = await xlsxEngine.parse(out.buffer);
      expect(merged.selfCheck(back).ok).toBe(true);
      expect(xlsxEngine.diff(model, back).counts).toEqual(NO_WORKBOOK_CHANGE);
      expect(changedParts(bytes, out.buffer)).toEqual([]);
    });
  },
);

/** The first paragraph with text, or the first paragraph. */
function paragraphToEdit(blocks: Array<{ kind: string; text: string }>): number {
  const withText = blocks.findIndex((block) => block.kind === 'p' && block.text.trim());
  return withText >= 0 ? withText : blocks.findIndex((block) => block.kind === 'p');
}

describe.each(FORMS.flatMap((form) => documents.map((listed) => [listed.file, form] as const)))(
  '%s (%s)',
  (file, form) => {
    const bytes = inForm(form, read(file));

    it('is read, and reads the same twice', async () => {
      const model = await docxEngine.parse(bytes);
      expect(model.blocks.length).toBeGreaterThan(0);
      const again = await docxEngine.parse(inForm(form, read(file)));
      expect(docxEngine.diff(model, again).counts).toEqual(NO_DOCUMENT_CHANGE);
    });

    it('is stamped without any other change', async () => {
      const stamped = await stampPackage(bytes, STAMP, { secret: SECRET });
      expect((await readStamp(stamped, { secret: SECRET }))?.verified).toBe(true);
      expect(newProblems(stamped, [bytes])).toEqual([]);
      const diff = docxEngine.diff(await docxEngine.parse(bytes), await docxEngine.parse(stamped));
      expect(diff.counts).toEqual(NO_DOCUMENT_CHANGE);
      expect(changedParts(bytes, stamped).filter((name) => !STAMP_PARTS.test(name))).toEqual([]);
      // written in the package's own form
      expect(stampForm(stamped)).toBe(formOfRelationships(part(bytes, '_rels/.rels')));
    });

    it('takes one edited paragraph, and a redline of it, changing that paragraph alone', async () => {
      const model = await docxEngine.parse(bytes);
      const index = paragraphToEdit(model.blocks);
      expect(index).toBeGreaterThanOrEqual(0);
      const text = `${model.blocks[index].text} Edited.`.trimStart();
      const edited = await applyParagraphEdits(bytes, [{ index, text }]);
      expect(newProblems(edited, [bytes])).toEqual([]);
      const after = await docxEngine.parse(edited);
      expect(after.blocks[index].text).toBe(text);
      // TestTableCellAlign.docx's only paragraph is empty: filled in, it is still a change.
      // A wording edit keeps a paragraph's text, not its links or field codes, which it
      // flattens (docx/write.ts withText): the comparison names what went, and nothing else
      const edit = docxEngine.diff(model, after);
      const flattened = edit.alsoDifferent ?? [];
      for (const said of flattened)
        expect(said).toMatch(
          new RegExp(`^(the codes of fields|where links point) in paragraph ${index + 1}$`),
        );
      expect(edit.counts).toEqual({
        ...NO_DOCUMENT_CHANGE,
        modified: 1,
        wordsAdded: 1,
        alsoDifferent: flattened.length,
        changes: 1 + flattened.length,
      });
      expect(changedParts(bytes, edited)).toEqual(['word/document.xml']);

      const author = 'Countersign test';
      const redline = await redlineDocx(bytes, edited, author, new Date('2026-12-10T00:00:00Z'));
      expect(newProblems(redline, [bytes])).toEqual([]);
      // read with its changes accepted, the redline is the edited document; it differs only in
      // the tracked changes it carries, which the comparison names
      const accepted = docxEngine.diff(after, await docxEngine.parse(redline));
      expect(accepted.alsoDifferent).toEqual([expect.stringMatching(/tracked/)]);
      expect(accepted.counts).toEqual({ ...NO_DOCUMENT_CHANGE, alsoDifferent: 1, changes: 1 });
      expect(changedParts(bytes, redline)).toEqual(['word/document.xml']);
      expect(part(redline, 'word/document.xml')).toMatch(
        new RegExp(`<w:ins [^>]*w:author="${author}"`),
      );
    });

    it('merges with itself into the same document, every other part as it was', async () => {
      const model = await docxEngine.parse(bytes);
      const merged = docxEngine.merge(model, model, model, {});
      expect(merged.conflicts).toEqual([]);
      const out = await merged.write({ base: bytes, main: bytes, branch: bytes });
      expect(newProblems(out.buffer, [bytes])).toEqual([]);
      const back = await docxEngine.parse(out.buffer);
      expect(merged.selfCheck(back).ok).toBe(true);
      expect(docxEngine.diff(model, back).counts).toEqual(NO_DOCUMENT_CHANGE);
      // the body is written anew; nothing else is
      expect(
        changedParts(bytes, out.buffer).filter((name) => name !== 'word/document.xml'),
      ).toEqual([]);
    });
  },
);

const cell = (model: WorkbookModel, sheet: string, r: number, c: number) =>
  model.sheets.find((candidate) => candidate.name === sheet)?.cells[`${r}:${c}`];
const byPavel = (xml: string): number => xml.match(/w:author="pavel"/g)?.length ?? 0;

describe('answers read by hand from the XML', () => {
  it('SampleSS.xlsx: its sheets, shared strings and a formula with Excel’s value', async () => {
    const model = await xlsxEngine.parse(read('xlsx/SampleSS.xlsx'));
    expect(model.sheets.map((sheet) => sheet.name)).toEqual([
      'First Sheet',
      'Sheet Number 2',
      'Sheet3',
    ]);
    // <c r="A1" t="s"><v>0</v></c>, string 0 "Test spreadsheet"
    expect(cell(model, 'First Sheet', 1, 1)?.value).toBe('Test spreadsheet');
    expect(cell(model, 'First Sheet', 2, 2)?.value).toBe('2nd row 2nd column');
    expect(cell(model, 'First Sheet', 4, 1)?.value).toBe('This one is red');
    // <c r="D7"><f>SUM(A7:C7)</f><v>13</v></c>
    expect(cell(model, 'Sheet Number 2', 7, 4)).toMatchObject({ formula: 'SUM(A7:C7)', value: 13 });
  });

  it('SampleSS.strict.xlsx, the same workbook saved as Strict Open XML, reads the same', async () => {
    const transitional = await xlsxEngine.parse(read('xlsx/SampleSS.xlsx'));
    const strict = await xlsxEngine.parse(read('xlsx/SampleSS.strict.xlsx'));
    expect(strict).toEqual(transitional);
  });

  it('right-to-left.xlsx: the Arabic sheet name', async () => {
    const model = await xlsxEngine.parse(read('xlsx/right-to-left.xlsx'));
    // <sheet name="عربى" sheetId="2" r:id="rId2"/>
    expect(model.sheets.map((sheet) => sheet.name)).toEqual(['English', 'عربى']);
  });

  it('SampleDoc.docx and rtl.docx: a paragraph’s text', async () => {
    const sample = await docxEngine.parse(read('docx/SampleDoc.docx'));
    expect(sample.blocks[0]).toMatchObject({ kind: 'p', text: 'I am a test document' });
    const rtl = await docxEngine.parse(read('docx/rtl.docx'));
    expect(rtl.blocks[0].text.startsWith('إسبانيا (الإسبانية: España)')).toBe(true);
  });

  it('delins.docx: pavel’s tracked changes read as accepted, and kept by a redline', async () => {
    const bytes = read('docx/delins.docx');
    const model = await docxEngine.parse(bytes);
    const texts = model.blocks.map((block) => block.text);
    // <w:ins w:author="pavel" …> paragraphs are there…
    expect(texts).toContain('March 2009: Apache Tika Release');
    // …and the paragraphs inside <w:del w:author="pavel" …> are not
    expect(texts.some((text) => text.includes('Tika Waylan'))).toBe(false);
    expect(texts.some((text) => text.includes('A pendant worn'))).toBe(false);
    // the model does not hold who made a change; a redline keeps them all
    const edited = await applyParagraphEdits(bytes, [
      { index: 0, text: 'Tika can be many things:' },
    ]);
    const redline = await redlineDocx(bytes, edited, 'R', new Date('2026-12-10T00:00:00Z'));
    expect(byPavel(part(redline, 'word/document.xml'))).toBe(
      byPavel(part(bytes, 'word/document.xml')),
    );
  });
});
