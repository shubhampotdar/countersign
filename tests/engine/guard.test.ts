/**
 * The twelve ways the first guard was got past (the C1 review), each as a
 * scaled-down file, and the design that stops them: one reader of the
 * archive whose verified parts are all any parser is given; counting that
 * fails closed; limits on everything a parser allocates.
 */
import ExcelJS from 'exceljs';
import JSZip from 'jszip';
import { afterEach, describe, expect, it, vi } from 'vitest';
import { Package, readPackage } from '../../src/engine/common/archive';
import {
  checkLimit,
  DEFAULT_LIMITS,
  EngineLimitError,
  type Limits,
} from '../../src/engine/common/limits';
import { must } from '../../src/engine/common/must';
import { docxEngine } from '../../src/engine/docx/engine';
import { parseDocx } from '../../src/engine/docx/parse';
import { redlineDocx } from '../../src/engine/docx/redline';
import { applyParagraphEdits } from '../../src/engine/docx/write';
import { readStamp, stampPackage } from '../../src/engine/stamp';
import { xlsxEngine } from '../../src/engine/xlsx/engine';
import { loadExcel, parseXlsx, readWorkbook } from '../../src/engine/xlsx/parse';
import { definedNameCells } from '../../src/engine/xlsx/size-check';
import { applyEdits, recalcXlsx } from '../../src/engine/xlsx/write';
import {
  documentParts,
  documentWithPart,
  ONE_CELL,
  oneSheet,
  workbookParts,
  worksheet,
} from './builders/packages';
import { expectInvalid, expectLimit, limits, MB, QUICKLY_MS, refusal } from './builders/refusals';
import { buildZip, endRecordOffset, type RawEntry } from './builders/zip';
import { cpuMsSince, cpuStart } from './builders/cpu-time';

const xlsx = (inner: string, workbookExtra = '', extra: RawEntry[] = []): Buffer =>
  buildZip([...oneSheet(inner, workbookExtra), ...extra]);

const docx = (body: string, extra: RawEntry[] = []): Buffer =>
  buildZip([...documentParts(body), ...extra]);

const cellCount = (model: { sheets: { cells: object }[] }): number =>
  model.sheets.reduce((sum, sheet) => sum + Object.keys(sheet.cells).length, 0);

/** Where each central directory record of a zip built here starts. */
function centralRecords(zip: Buffer): number[] {
  const end = endRecordOffset(zip);
  const records: number[] = [];
  for (let at = zip.readUInt32LE(end + 16); at < end;) {
    records.push(at);
    at += 46 + zip.readUInt16LE(at + 28) + zip.readUInt16LE(at + 30) + zip.readUInt16LE(at + 32);
  }
  return records;
}

/** A merged range spelled `ref`, after one ordinary cell. */
const merged = (ref: string): string =>
  `${ONE_CELL}<mergeCells count="1"><mergeCell ${ref}/></mergeCells>`;

/** 2,000 declared cells: over a limit of 1,000. */
const SMALL_CELLS = limits({ cells: 1000 });

describe('1. the directory is pinned, so every reader would see the same parts', () => {
  it('refuses an end record that counts fewer parts than the directory holds (p01 A, p01b)', async () => {
    // a 20 MB part past the count, which a reader that trusts the records would find and inflate
    const hidden = { name: 'docProps/custom.xml', content: Buffer.alloc(20 * MB, 0x20) };
    const file = buildZip([...oneSheet(ONE_CELL), hidden]);
    const end = endRecordOffset(file);
    const counted = file.readUInt16LE(end + 10) - 1;
    file.writeUInt16LE(counted, end + 8);
    file.writeUInt16LE(counted, end + 10);
    const error = await expectInvalid(() => parseXlsx(file), 'damaged');
    expect(error.message).toMatch(/holds more than its end record counts/);
    await expectInvalid(() => readStamp(file), 'damaged');
  });

  it('refuses a directory that does not end where the end record starts (p01 B)', async () => {
    const file = xlsx(ONE_CELL);
    const end = endRecordOffset(file);
    // a gap before the end record, or bytes before the archive: both shift where other readers look
    const gapped = Buffer.concat([file.subarray(0, end), Buffer.alloc(64), file.subarray(end)]);
    const prepended = Buffer.concat([file.subarray(0, 30), Buffer.alloc(34), file]);
    for (const bad of [gapped, prepended])
      expect((await expectInvalid(() => parseXlsx(bad), 'damaged')).message).toMatch(
        /not where its end record says/,
      );
  });

  it('refuses end records that disagree with themselves', async () => {
    const file = xlsx(ONE_CELL);
    const end = endRecordOffset(file);
    const twice = Buffer.from(file);
    twice.writeUInt16LE(twice.readUInt16LE(end + 8) - 1, end + 8);
    expect((await expectInvalid(() => parseXlsx(twice), 'damaged')).message).toMatch(
      /counts its parts twice/,
    );
    const disks = Buffer.from(file);
    disks.writeUInt16LE(1, end + 4);
    await expectInvalid(() => parseXlsx(disks), 'unsupported');
    const commentLength = Buffer.from(file);
    commentLength.writeUInt16LE(1, end + 20);
    expect((await expectInvalid(() => parseXlsx(commentLength), 'damaged')).message).toMatch(
      /does not match its length/,
    );
  });

  it('refuses a directory cut short, garbled, or pointing at the wrong place', async () => {
    const file = xlsx(ONE_CELL);
    const end = endRecordOffset(file);
    const records = centralRecords(file);
    const more = Buffer.from(file);
    more.writeUInt16LE(records.length + 1, end + 8);
    more.writeUInt16LE(records.length + 1, end + 10);
    expect((await expectInvalid(() => parseXlsx(more), 'damaged')).message).toMatch(/cut short/);
    const garbled = Buffer.from(file);
    garbled.writeUInt32LE(0, records[1]);
    expect((await expectInvalid(() => parseXlsx(garbled), 'damaged')).message).toMatch(/garbled/);
    const moved = Buffer.from(file);
    moved.writeUInt32LE(moved.readUInt32LE(records[1] + 42) + 1, records[1] + 42);
    expect((await expectInvalid(() => parseXlsx(moved), 'damaged')).message).toMatch(
      /not where its directory says/,
    );
    const last = must(records.at(-1), 'a last record');
    const local = file.readUInt32LE(last + 42);
    const overrun = Buffer.from(file);
    const longer = overrun.readUInt32LE(last + 20) + 10_000;
    overrun.writeUInt32LE(longer, last + 20);
    overrun.writeUInt32LE(longer, local + 18);
    expect((await expectInvalid(() => parseXlsx(overrun), 'damaged')).message).toMatch(
      /runs into the directory/,
    );
  });

  it('refuses a local header that disagrees with the directory, unless it defers to a data descriptor (p09)', async () => {
    const file = xlsx(ONE_CELL);
    const record = centralRecords(file)[2];
    const local = file.readUInt32LE(record + 42);
    for (const [offset, bytes] of [
      [8, 2],
      [14, 4],
      [18, 4],
      [22, 4],
    ]) {
      const changed = Buffer.from(file);
      if (bytes === 2)
        changed.writeUInt16LE(changed.readUInt16LE(local + offset) ^ 8, local + offset);
      else changed.writeUInt32LE(changed.readUInt32LE(local + offset) + 1, local + offset);
      expect((await expectInvalid(() => parseXlsx(changed), 'damaged')).message).toMatch(
        /header of a part disagrees with its directory/,
      );
    }
    const deferred = Buffer.from(file);
    deferred.writeUInt16LE(deferred.readUInt16LE(local + 6) | 0x0008, local + 6);
    for (const offset of [14, 18, 22]) deferred.writeUInt32LE(0, local + offset);
    expect((await parseXlsx(deferred)).sheets).toHaveLength(1);
  });

  it('refuses a stored part that gives two sizes', async () => {
    const twoSizes = buildZip([{ name: 'a.xml', content: '<a/>', stored: true, declaredSize: 5 }]);
    expect((await expectInvalid(() => parseXlsx(twoSizes), 'damaged')).message).toMatch(
      /two different sizes/,
    );
  });
});

describe('2. every part has one name, and parsers get only the parts read under it', () => {
  it.each([
    'xl/./workbook.xml',
    './xl/workbook.xml',
    'xl//workbook.xml',
    'xl/worksheets/../workbook.xml',
    'xl/workbook.xml\u007f',
  ])('refuses the name %j, which other readers normalise', async (name) => {
    const file = buildZip([...oneSheet(ONE_CELL), { name, content: '<x/>' }]);
    await expectInvalid(() => parseXlsx(file), 'unsafe');
  });

  it('drops empty folder entries and refuses a folder entry with content', async () => {
    const folders = buildZip([{ name: 'xl/', content: '' }, ...oneSheet(ONE_CELL)]);
    expect((await parseXlsx(folders)).sheets).toHaveLength(1);
    const full = buildZip([{ name: 'xl/', content: 'x' }, ...oneSheet(ONE_CELL)]);
    await expectInvalid(() => parseXlsx(full), 'unsafe');
  });

  it('reads a name as UTF-8 only when the part says so, and then only valid UTF-8 (p02)', async () => {
    const image = { name: 'xl/media/é.png', content: 'x' };
    const unflagged = buildZip([...oneSheet(ONE_CELL), image]);
    expect((await expectInvalid(() => parseXlsx(unflagged), 'unsafe')).message).toMatch(
      /unstated encoding/,
    );
    const flagged = buildZip([...oneSheet(ONE_CELL), { ...image, flags: 0x0800 }]);
    expect((await parseXlsx(flagged)).sheets).toHaveLength(1);
    // é is C3 A9; C3 28 is not UTF-8
    const invalid = Buffer.from(flagged.toString('latin1').replaceAll('Ã©', 'Ã('), 'latin1');
    await expectInvalid(() => parseXlsx(invalid), 'unsafe');
  });

  it('refuses a Unicode Path field even when it repeats the name (p02)', async () => {
    const name = Buffer.from('xl/media/a.png', 'utf8');
    const field = Buffer.alloc(9 + name.length);
    field.writeUInt16LE(0x7075, 0);
    field.writeUInt16LE(5 + name.length, 2);
    name.copy(field, 9);
    const file = buildZip([
      ...oneSheet(ONE_CELL),
      { name: 'xl/media/a.png', content: 'x', extra: field },
    ]);
    await expectInvalid(() => parseXlsx(file), 'unsafe');
  });

  it('checks every XML part, wherever ExcelJS might find it (p09)', async () => {
    const doctype = '<?xml version="1.0"?><!DOCTYPE w [<!ENTITY a "b">]><worksheet/>';
    const nested = buildZip([
      ...oneSheet(ONE_CELL),
      { name: 'custom/xl/worksheets/sheet1.xml', content: doctype },
    ]);
    await expectInvalid(() => parseXlsx(nested), 'unsafe');
    // ExcelJS would read this as a worksheet too: a part it would take for one of the workbook's
    // own, elsewhere, is refused before anything counts it (the server's tenth look)
    const elsewhere = buildZip([
      ...oneSheet(ONE_CELL),
      { name: 'custom/xl/worksheets/sheet7.xml', content: worksheet(merged('ref="A2:J201"')) },
    ]);
    await expectInvalid(() => parseXlsx(elsewhere, SMALL_CELLS), 'unsafe');
  });

  it('never gives ExcelJS a part it did not check as XML (p09)', async () => {
    const laughs =
      '<?xml version="1.0"?><!DOCTYPE l [<!ENTITY a "aaaaaaaaaa"><!ENTITY b "&a;&a;&a;&a;&a;&a;&a;&a;&a;&a;"><!ENTITY c "&b;&b;&b;&b;&b;&b;&b;&b;&b;&b;">]><worksheet>&c;</worksheet>';
    const file = buildZip([
      ...oneSheet(ONE_CELL),
      { name: 'xl/worksheets/sheet1.xml.bin', content: laughs },
      { name: 'xl/worksheets/sheet2.xml.bak', content: worksheet(merged('ref="A2:J201"')) },
    ]);
    const started = cpuStart();
    const model = await parseXlsx(file, SMALL_CELLS);
    expect(model.sheets.map((sheet) => sheet.name)).toEqual(['S1']);
    expect(cellCount(model)).toBe(1);
    expect(cpuMsSince(started)).toBeLessThan(QUICKLY_MS);
  });

  it('gives ExcelJS images only when the workbook will be written out', async () => {
    const workbook = new ExcelJS.Workbook();
    const sheet = workbook.addWorksheet('S');
    sheet.getCell('A1').value = 1;
    const image = Buffer.from('not really a picture, but ExcelJS does not look');
    sheet.addImage(workbook.addImage({ buffer: image, extension: 'png' } as never), 'B2:D5');
    const file = Buffer.from((await workbook.xlsx.writeBuffer()) as ArrayBuffer);
    expect(cellCount(await parseXlsx(file))).toBe(1);
    const rewritten = await JSZip.loadAsync(await recalcXlsx(file));
    const kept = must(rewritten.file('xl/media/image1.png'), 'the image');
    expect(Buffer.from(await kept.async('uint8array'))).toEqual(image);
  });

  it('hands parsers an archive of the verified bytes, part for part', async () => {
    const file = xlsx(ONE_CELL, '', [{ name: 'docProps/thumbnail.jpeg', content: 'jpeg' }]);
    const pkg = readPackage(file, DEFAULT_LIMITS);
    const fromArchive = await JSZip.loadAsync(pkg.archive());
    for (const name of pkg.names) {
      const content = must(pkg.content(name), name);
      const archived = must(fromArchive.file(name), name);
      const zipped = must(pkg.jszip().file(name), name);
      expect(Buffer.from(await archived.async('uint8array'))).toEqual(content);
      expect(Buffer.from(await zipped.async('uint8array'))).toEqual(content);
    }
    // only a package the workbook reader read and counted may reach ExcelJS
    await expect(loadExcel(pkg, DEFAULT_LIMITS)).rejects.toThrow(/readWorkbook/);
    expect(pkg).toBeInstanceOf(Package);
  });
});

describe('3. column bounds are counted, and refused beyond Excel’s 16,384', () => {
  it.each([
    'min="1" max="4294967295"',
    'min="1" max="16385"',
    'min="0" max="1"',
    'min="5" max="4"',
    'min="1" max="1e3"',
    'min="1" max="0x10"',
    'min="1" max=" 3"',
    'max="3"',
  ])('refuses <col %s>', async (bounds) => {
    const file = xlsx(`<cols><col ${bounds} width="9"/></cols>${ONE_CELL}`);
    await expectInvalid(() => parseXlsx(file), 'unsafe');
  });

  it('counts a column format nothing towards columns, as ExcelJS gets it clipped to the cells', async () => {
    const file = xlsx(`<cols><col min="1" max="16384" width="9"/></cols>${ONE_CELL}`);
    expect((await parseXlsx(file, limits({ columns: 1 }))).sheets).toHaveLength(1);
    // the cells' own reach still counts
    const wide = xlsx('<sheetData><row r="1"><c r="XFD1"><v>1</v></c></row></sheetData>');
    await expectLimit(() => parseXlsx(wide, limits({ columns: 16_383 })), 'columns');
  });
});

describe('4. every spelling the parser understands is counted, or refused', () => {
  it.each([
    ['single quotes', merged("ref='A2:J201'")],
    ['spaces around =', merged('ref = "A2:J201"')],
    ['a reversed range', merged('ref="J201:A2"')],
    ['absolute references', merged('ref="$A$2:$J$201"')],
  ])('counts a range written with %s', async (_spelling, inner) => {
    await expectLimit(() => parseXlsx(xlsx(inner), SMALL_CELLS), 'cells');
  });

  // a validation's range is no cells: only stored cells count (the real-file run, report 2:
  // a 39-cell template counted as 1,049,275)
  it('reads a data validation in single quotes without counting its range as cells', async () => {
    const inner = `${ONE_CELL}<dataValidations count="1"><dataValidation type="whole" sqref='B1 A2:J201'><formula1>0</formula1></dataValidation></dataValidations>`;
    expect((await parseXlsx(xlsx(inner), SMALL_CELLS)).sheets).toHaveLength(1);
  });

  it.each([
    ['a character reference', merged('ref="A2:J&#50;01"')],
    ['a character ExcelJS skips', merged('ref="A2:J_201"')],
    ['lower case', merged('ref="a2:j201"')],
    ['a leading zero', merged('ref="A2:J0201"')],
    ['three parts', merged('ref="A2:B3:J201"')],
    ['a row past the sheet', merged('ref="A2:J1048577"')],
    ['a column past the sheet', merged('ref="A2:XFE3"')],
    ['a whole column, which merges cannot be', merged('ref="A:J"')],
    ['a cell with junk', '<sheetData><row r="1"><c r="A1x"><v>1</v></c></row></sheetData>'],
    ['a cell without a reference', '<sheetData><row r="1"><c><v>1</v></c></row></sheetData>'],
    ['a row without a number', '<sheetData><row><c r="A1"><v>1</v></c></row></sheetData>'],
  ])('refuses a reference written with %s', async (_spelling, inner) => {
    const error = await expectInvalid(() => parseXlsx(xlsx(inner)), 'unsafe');
    expect(error.message).toMatch(/in a form Excel does not write/);
  });

  it('reads a defined name’s range without counting it as cells, however it is written', async () => {
    for (const range of ['S1!$A$1:$J$200', "'S1'!$A$1:$J$200", '$A$1:$J$200']) {
      const model = await parseXlsx(
        xlsx(
          ONE_CELL,
          `<definedNames><definedName name="All">${range}</definedName></definedNames>`,
        ),
        SMALL_CELLS,
      );
      expect(model.sheets).toHaveLength(1);
    }
    expect(definedNameCells('S1!$A$1:$J$200')).toBe(2000);
    expect(definedNameCells('S1!$A:$J')).toBeLessThanOrEqual(1);
  });

  it.each([
    ['a comment', 'S1!$A$1:$J$<!-- -->200'],
    ['a character reference', 'S1!&#36;A&#36;1:&#36;J&#36;200'],
    ['a CDATA section', 'S1!$A$1:$J$<![CDATA[200]]>'],
  ])('refuses a defined name split by %s (p03 name, name-ref)', async (_what, text) => {
    const file = xlsx(
      ONE_CELL,
      `<definedNames><definedName name="All">${text}</definedName></definedNames>`,
    );
    await expectInvalid(() => parseXlsx(file), 'unsafe');
  });
});

/** The default limits with the cell limit replaced by anything at all. */
const cellLimit = (cells: unknown): Limits => ({ ...DEFAULT_LIMITS, cells: cells as number });

describe('5. a count that is not a number, or a missing limit, refuses', () => {
  it('passes only a number no greater than the limit', () => {
    expect(() => checkLimit(cellLimit(10), 'cells', 10)).not.toThrow();
    for (const [limit, actual] of [
      [10, 11],
      [10, Number.NaN],
      [10, Number.POSITIVE_INFINITY],
      [Number.NaN, 5],
      [undefined, 5],
      ['10', 5],
    ])
      expect(() => checkLimit(cellLimit(limit), 'cells', actual as number)).toThrow(
        EngineLimitError,
      );
  });

  it('says what it can about a count too large to hold and a limit not given', () => {
    expect(new EngineLimitError('cells', 1000, Number.POSITIVE_INFINITY).message).toMatch(
      /^The workbook has more than 1,000 cells/,
    );
    expect(new EngineLimitError('cells', 1000, 1001).message).toMatch(
      /^The workbook has at least 1,001 cells/,
    );
    expect(new EngineLimitError('cells', Number.NaN, 4).message).toMatch(
      /no number for its limit "cells"/,
    );
  });

  it('refuses a defined name whose rows overflow, however low the limit (p03 nan)', async () => {
    const huge = '9'.repeat(400);
    const rows = Array.from(
      { length: 600 },
      (_, i) =>
        `<row r="${i + 1}"><c r="A${i + 1}"><v>1</v></c><c r="B${i + 1}"><v>1</v></c></row>`,
    ).join('');
    const file = xlsx(
      `<sheetData>${rows}</sheetData>`,
      `<definedNames><definedName name="x">S1!$A$${huge}:$B$${huge}</definedName></definedNames>`,
    );
    await expectLimit(() => parseXlsx(file, SMALL_CELLS), 'cells');
    await expectLimit(() => parseXlsx(file), 'cells');
    for (const inner of [`<sheetData><row r="${huge}"/></sheetData>`, merged(`ref="A1:B${huge}"`)])
      await expectInvalid(() => parseXlsx(xlsx(inner)), 'unsafe');
  });

  it('refuses a file when a limit is missing', async () => {
    for (const cells of [undefined, '10', Number.NaN])
      await expectLimit(() => parseXlsx(xlsx(ONE_CELL), { limits: cellLimit(cells) }), 'cells');
  });

  it('refuses a file when the depth limit is not a number, whoever reads it (n10)', async () => {
    for (const depth of [undefined, '256', Number.NaN]) {
      const options = { limits: { ...DEFAULT_LIMITS, depth: depth as number } };
      await expectLimit(() => parseXlsx(xlsx(ONE_CELL), options), 'depth');
      await expectLimit(() => parseDocx(docx('<w:p/>'), options), 'depth');
      await expectLimit(() => readStamp(docx('<w:p/>'), options), 'depth');
    }
  });
});

describe('6. every element counts, not only paragraphs, rows and cells', () => {
  it('counts elements the reader ignores (p05 elements)', async () => {
    const ignored = `${ONE_CELL}<extLst>${'<ext uri="x"/>'.repeat(2000)}</extLst>`;
    await expectLimit(() => parseXlsx(xlsx(ignored), limits({ elements: 1000 })), 'elements');
    const runs = `<w:p>${'<w:r/>'.repeat(3000)}</w:p>`;
    await expectLimit(
      () => parseDocx(docx(runs), limits({ documentNodes: 1000 })),
      'documentNodes',
    );
  });

  it('counts every node of a document: attributes and runs of text too (n02 attrs, text; n03)', async () => {
    const attributes = Array.from({ length: 100 }, (_, k) => `a${k}="v"`).join(' ');
    // 20 elements and 2,000 attributes
    const attributed = `<w:p>${`<w:r ${attributes}/>`.repeat(20)}</w:p>`;
    await expectLimit(
      () => parseDocx(docx(attributed), limits({ documentNodes: 1000 })),
      'documentNodes',
    );
    // 600 elements and 600 runs of text
    const texts = `<w:p>${'x<w:r/>'.repeat(600)}</w:p>`;
    await expectLimit(
      () => parseDocx(docx(texts), limits({ documentNodes: 1000 })),
      'documentNodes',
    );
    // namespace declarations are attributes: each makes a new scope in the reader
    const scopes = `<w:p>${'<w:r xmlns:q="u"/>'.repeat(600)}</w:p>`;
    await expectLimit(
      () => parseDocx(docx(scopes), limits({ documentNodes: 1000 })),
      'documentNodes',
    );
    // the same document within the limit
    expect((await parseDocx(docx(texts), limits({ documentNodes: 2000 }))).blocks).toHaveLength(1);
  });

  it("refuses markup Word never writes in a document's text (n02 pi, comment)", async () => {
    for (const markup of ['<!---->', '<?a?>', '<![CDATA[x]]>']) {
      const error = await expectInvalid(
        () => parseDocx(docx(`<w:p>${markup}</w:p>`)),
        'unsupported',
      );
      expect(error.message).toContain('Word never writes');
    }
    // an instruction outside the root too; the XML declaration is not one
    await expectInvalid(() => parseDocx(buildZip(documentParts('', '<?a?>'))), 'unsupported');
    expect((await parseDocx(docx('<w:p/>'))).blocks).toHaveLength(1);
    // other parts may hold comments, as some writers put them there
    const commented = docx('<w:p/>', [
      { name: 'word/settings.xml', content: '<?xml version="1.0"?><!-- c --><w:settings/>' },
    ]);
    expect((await parseDocx(commented)).blocks).toHaveLength(1);
  });

  it('counts paragraphs under any prefix (p05 prefix)', async () => {
    const body =
      `<x:p xmlns:x="http://schemas.openxmlformats.org/wordprocessingml/2006/main"/>`.repeat(30);
    await expectLimit(() => parseDocx(docx(body), limits({ paragraphs: 20 })), 'paragraphs');
  });

  it('counts the rows a sheet reaches, empty or not (p03 rows)', async () => {
    const far = '<sheetData><row r="1048576"><c r="A1048576"><v>1</v></c></row></sheetData>';
    await expectLimit(() => parseXlsx(xlsx(far), limits({ rows: 1_000_000 })), 'rows');
    expect((await parseXlsx(xlsx(far))).sheets[0].rowCount).toBe(1_048_576);
  });

  it('counts the columns sheets reach together (p03 far)', async () => {
    const far = worksheet('<sheetData><row r="1"><c r="XFD1"><v>1</v></c></row></sheetData>');
    const file = buildZip(workbookParts([far, far]));
    await expectLimit(() => parseXlsx(file, limits({ columns: 20_000 })), 'columns');
  });
});

/** A number format that shows a literal text, `length` characters in all. */
const literalFormat = (length: number): string => `&quot;${'x'.repeat(length - 3)}&quot;0`;

/** A workbook with a styles part whose one number format is `code`, used by `cells` cells. */
function formatted(code: string, cells: number): Buffer {
  const rows = Array.from(
    { length: cells },
    (_, i) => `<row r="${i + 1}"><c r="A${i + 1}" s="1"><v>${i}</v></c></row>`,
  ).join('');
  const styles = `<?xml version="1.0" encoding="UTF-8"?><styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><numFmts count="1"><numFmt numFmtId="164" formatCode="${code}"/></numFmts><fonts count="1"><font/></fonts><fills count="1"><fill/></fills><borders count="1"><border/></borders><cellStyleXfs count="1"><xf/></cellStyleXfs><cellXfs count="2"><xf/><xf numFmtId="164" applyNumberFormat="1"/></cellXfs></styleSheet>`;
  return xlsx(`<sheetData>${rows}</sheetData>`, '', [{ name: 'xl/styles.xml', content: styles }]);
}

describe('7. text the model repeats per cell is counted per cell', () => {
  it('counts a shared rich text once for every cell that shows it (p03 richtext)', async () => {
    const strings = `<?xml version="1.0" encoding="UTF-8"?><sst xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><si><r><t>${'a'.repeat(1000)}</t></r><r><t>b</t></r></si></sst>`;
    const rows = Array.from(
      { length: 200 },
      (_, i) => `<row r="${i + 1}"><c r="A${i + 1}" t="s"><v>0</v></c></row>`,
    ).join('');
    const file = xlsx(`<sheetData>${rows}</sheetData>`, '', [
      { name: 'xl/sharedStrings.xml', content: strings },
    ]);
    await expectLimit(() => parseXlsx(file, limits({ text: 100_000 })), 'text');
    expect(cellCount(await parseXlsx(file))).toBe(200);
  });

  it('refuses a string longer than Excel allows, shared or inline', async () => {
    const long = 'a'.repeat(32_768);
    const shared = xlsx(ONE_CELL, '', [
      {
        name: 'xl/sharedStrings.xml',
        content: `<sst xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><si><t>${long}</t></si></sst>`,
      },
    ]);
    await expectLimit(() => parseXlsx(shared), 'stringLength');
    const inline = xlsx(
      `<sheetData><row r="1"><c r="A1" t="inlineStr"><is><t>${long}</t></is></c></row></sheetData>`,
    );
    await expectLimit(() => parseXlsx(inline), 'stringLength');
  });

  it('refuses a number format longer than Excel allows, and counts what formats display (p11)', async () => {
    await expectLimit(() => parseXlsx(formatted(literalFormat(256), 10)), 'formatLength');
    const longest = formatted(literalFormat(255), 500);
    await expectLimit(() => parseXlsx(longest, limits({ text: 100_000 })), 'text');
    expect(cellCount(await parseXlsx(longest))).toBe(500);
  });
});

describe('8. merged ranges are counted, one-cell ranges included', () => {
  it('refuses more merged ranges than the limit (p03 merges)', async () => {
    const ranges = Array.from(
      { length: 11 },
      (_, i) => `<mergeCell ref="A${2 * i + 2}:B${2 * i + 2}"/>`,
    );
    const file = xlsx(`${ONE_CELL}<mergeCells count="11">${ranges.join('')}</mergeCells>`);
    await expectLimit(() => parseXlsx(file, limits({ mergedRanges: 10 })), 'mergedRanges');
  });

  it('counts a merged range of one cell (p03 merges2)', async () => {
    const file = xlsx(merged('ref="B2"'));
    await expectLimit(() => parseXlsx(file, limits({ mergedRanges: 0 })), 'mergedRanges');
    expect((await parseXlsx(file)).sheets).toHaveLength(1);
  });
});

describe('9. no pattern backtracks over a broken tag (p04, p04b)', () => {
  it('refuses 2 MB of unclosed tags at once', async () => {
    const sheet = xlsx(`${ONE_CELL}${'<mergeCell '.repeat(200_000)}`);
    await expectInvalid(() => parseXlsx(sheet), 'damaged');
    const book = buildZip(
      workbookParts([worksheet(ONE_CELL)]).map((entry) =>
        entry.name === 'xl/workbook.xml'
          ? {
              ...entry,
              content: `${String(entry.content).replace('</workbook>', '')}${'<definedName '.repeat(200_000)}`,
            }
          : entry,
      ),
    );
    await expectInvalid(() => parseXlsx(book), 'damaged');
  });
});

/** A document whose custom properties part is `xml`. */
const withProperties = (xml: string): Buffer =>
  docx('<w:p><w:r><w:t>x</w:t></w:r></w:p>', [{ name: 'docProps/custom.xml', content: xml }]);

const PROPERTIES = (inner: string): string =>
  `<?xml version="1.0" encoding="UTF-8"?><Properties xmlns="http://schemas.openxmlformats.org/officeDocument/2006/custom-properties" xmlns:vt="http://schemas.openxmlformats.org/officeDocument/2006/docPropsVTypes">${inner}</Properties>`;

describe('10. the version stamp is read in one pass, from a part of bounded size', () => {
  it('refuses unfinished properties at once (p07)', async () => {
    for (const n of [125, 500, 2000]) {
      const open = PROPERTIES(
        `<property fmtid="{x}" pid="2" name="CountersignX"><vt:lpwstr>v`.repeat(n),
      );
      const { ms } = await refusal(() => readStamp(withProperties(open)));
      expect(ms).toBeLessThan(QUICKLY_MS);
    }
  });

  it('refuses properties laid out other than as Office lays them out', async () => {
    for (const inner of [
      '<property name="a"><property name="CountersignVersion"><vt:lpwstr>1</vt:lpwstr></property></property>',
      '<op:property xmlns:op="x" name="CountersignVersion"><vt:lpwstr>1</vt:lpwstr></op:property>',
    ])
      expect(
        (await expectInvalid(() => readStamp(withProperties(PROPERTIES(inner))), 'damaged'))
          .message,
      ).toMatch(/not laid out as Office lays them out/);
  });

  it('refuses a properties part far larger than a stamp', async () => {
    const big = PROPERTIES(
      `<property fmtid="{x}" pid="2" name="Big"><vt:lpwstr>${'a'.repeat(MB)}</vt:lpwstr></property>`,
    );
    await expectInvalid(() => readStamp(withProperties(big)), 'unsafe');
  });

  it('keeps other properties when it stamps, and reads its own back', async () => {
    const theirs = PROPERTIES(
      '<property fmtid="{x}" pid="2" name="Client"><vt:lpwstr>A &amp; B</vt:lpwstr></property>',
    );
    const stamp = {
      versionId: 1,
      fileId: 1,
      fileName: 'x.docx',
      label: 'Main version 1',
      sha256: '0'.repeat(64),
      downloadedAt: '2026-12-10T00:00:00Z',
    };
    const stamped = await stampPackage(withProperties(theirs), stamp);
    const part = must((await JSZip.loadAsync(stamped)).file('docProps/custom.xml'), 'properties');
    const xml = await part.async('string');
    expect(xml).toContain('<vt:lpwstr>A &amp; B</vt:lpwstr>');
    expect((await readStamp(stamped))?.stamp).toEqual(stamp);
  });
});

/** Silence the console; the function returned checks nothing was written to it. */
function quiet(): () => void {
  const spies = (['log', 'warn', 'error', 'info', 'debug'] as const).map((method) =>
    vi.spyOn(console, method).mockImplementation(() => {}),
  );
  return () => {
    for (const spy of spies) expect(spy).not.toHaveBeenCalled();
  };
}

/** A paragraph whose run sits inside `n` nested insertions. */
const nestedInsertions = (n: number): string =>
  `<w:p>${'<w:ins w:id="1" w:author="a">'.repeat(n)}<w:r><w:t>deep</w:t></w:r>${'</w:ins>'.repeat(n)}</w:p>`;

describe('11. the document reader is quiet, bounded and typed', () => {
  afterEach(() => vi.restoreAllMocks());

  it('refuses XML the parser cannot read without writing to the console (p08)', async () => {
    const checkQuiet = quiet();
    await expectInvalid(() => parseDocx(docx('<w:p><w:r><w:t>&c;</w:t></w:r></w:p>')), 'damaged');
    // passes the scan, fails in xmldom: a prefix never declared
    const error = await expectInvalid(() => parseDocx(docx('<x:p/>')), 'damaged');
    expect(error.message).toBe('The document is damaged: its text is not well-formed XML.');
    checkQuiet();
  });

  it('reads deep revisions without recursion and refuses deeper ones (p05b)', async () => {
    const model = await parseDocx(docx(nestedInsertions(240)));
    expect(JSON.stringify(model.blocks)).toContain('deep');
    await expectLimit(() => parseDocx(docx(nestedInsertions(300))), 'depth');
    // refused where it passes the limit, not after reading all of it
    await expectLimit(() => parseDocx(docx(nestedInsertions(100_000))), 'depth');
  });

  it('refuses a document with no body', async () => {
    const file = buildZip(
      documentWithPart(
        '<?xml version="1.0"?><w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:background/></w:document>',
      ),
    );
    expect((await expectInvalid(() => parseDocx(file), 'damaged')).message).toMatch(/no body/);
  });

  it('never quotes the file in a refusal or attaches what a parser said (p10)', async () => {
    const error = await expectInvalid(
      () => parseXlsx(xlsx('<sheetData><row r="1"><c r="SECRETCELLTEXT1"/></row></sheetData>')),
      'unsafe',
    );
    expect(error.message).not.toMatch(/SECRET/);
  });
});

describe('12. no compression-ratio rule: absolute sizes stop a bomb', () => {
  it('accepts ordinary files that compress very well (p06)', async () => {
    const bitmap = docx('<w:p><w:r><w:t>Logo</w:t></w:r></w:p>', [
      { name: 'word/media/image1.bmp', content: Buffer.alloc(6 * MB, 0xff) },
    ]);
    expect(bitmap.length * 500).toBeLessThan(6 * MB);
    expect((await parseDocx(bitmap)).blocks).toHaveLength(1);
    const rows = Array.from(
      { length: 20_000 },
      (_, i) =>
        `<row r="${i + 1}"><c r="A${i + 1}"><v>0</v></c><c r="B${i + 1}"><v>0</v></c></row>`,
    ).join('');
    expect(cellCount(await parseXlsx(xlsx(`<sheetData>${rows}</sheetData>`)))).toBe(40_000);
  });

  it('refuses a part over the part limit from its declared size, before inflating it', async () => {
    const bomb = buildZip([
      ...oneSheet(ONE_CELL),
      { name: 'xl/media/a.bin', content: 'x', declaredSize: DEFAULT_LIMITS.partBytes + 1 },
    ]);
    const error = await expectLimit(() => parseXlsx(bomb), 'partBytes');
    expect(error.message).toMatch(
      /^One part of the file unpacks to 64\.1 MB, more than the limit of 64 MB\. Open it in Excel or Word and save it again/,
    );
  });

  it('rounds sizes away from the limit, so a refusal never names two equal sizes', () => {
    expect(new EngineLimitError('uncompressedBytes', 3 * MB, 3 * MB + 1).message).toMatch(
      /^The file unpacks to 3\.1 MB, more than the limit of 3 MB\. /,
    );
  });
});

/** A styles part holding `fonts` and `fills`, each a list of elements, and `after` after the cell formats. */
const styles = (fonts: string, fills = '<fill/>', after = ''): RawEntry => ({
  name: 'xl/styles.xml',
  content: `<?xml version="1.0"?><styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><fonts><font/>${fonts}</fonts><fills>${fills}</fills><borders><border/></borders><cellStyleXfs><xf/></cellStyleXfs><cellXfs><xf/><xf fontId="1" fillId="0"/></cellXfs>${after}</styleSheet>`,
});

/** A font with a name and a colour. */
const font = (name: string, rgb = 'FF000000'): string =>
  `<font><color rgb="${rgb}"/><name val="${name}"/></font>`;
/** A one-cell workbook with these styles. */
const styledBook = (style: RawEntry): Buffer => xlsx(ONE_CELL, '', [style]);
/** A gradient fill with this many stops. */
const gradient = (stops: number): string =>
  `<fill><gradientFill>${'<stop position="0"><color rgb="FF000000"/></stop>'.repeat(stops)}</gradientFill></fill>`;
/** Three rows formatted as whole rows with style `s`. */
const rows = (style: string): string =>
  `<sheetData>${[1, 2, 3].map((r) => `<row r="${r}" s="${style}" customFormat="1"/>`).join('')}</sheetData>`;
/** A theme part of about this many bytes. */
const theme = (name: string, bytes: number): RawEntry => ({
  name,
  content: `<?xml version="1.0"?><a:theme xmlns:a="t">${' '.repeat(bytes)}</a:theme>`,
});

describe('7. what a parser allocates beyond the elements (second review, group B)', () => {
  it("refuses a style value past Excel's own maxima, which ExcelJS copies into every styled row (n04)", async () => {
    expect(cellCount(await parseXlsx(styledBook(styles(font('F'.repeat(31))))))).toBe(1);
    await expectInvalid(() => parseXlsx(styledBook(styles(font('F'.repeat(32))))), 'unsupported');
    // a name spelled with references is measured as decoded: 31 characters
    expect(cellCount(await parseXlsx(styledBook(styles(font('&amp;'.repeat(31))))))).toBe(1);
    await expectInvalid(() => parseXlsx(styledBook(styles(font('F', 'FF0000001')))), 'unsupported');
    const named = `<cellStyles><cellStyle name="${'n'.repeat(256)}" xfId="0"/></cellStyles>`;
    await expectInvalid(
      () => parseXlsx(styledBook(styles(font('F'), '<fill/>', named))),
      'unsupported',
    );
    expect(cellCount(await parseXlsx(styledBook(styles(font('F'), gradient(16)))))).toBe(1);
    await expectInvalid(
      () => parseXlsx(styledBook(styles(font('F'), gradient(17)))),
      'unsupported',
    );
    // stops are counted per gradient
    expect(
      cellCount(await parseXlsx(styledBook(styles(font('F'), gradient(10) + gradient(10))))),
    ).toBe(1);
  });

  it('counts rows formatted as whole rows, each a copy of its style (n04)', async () => {
    const style = styles('<font><name val="F"/></font>');
    await expectLimit(
      () => parseXlsx(xlsx(rows('1'), '', [style]), limits({ styledRows: 2 })),
      'styledRows',
    );
    // a row whose style reads as 0 has none
    expect(
      (await parseXlsx(xlsx(rows('0'), '', [style]), limits({ styledRows: 2 }))).sheets,
    ).toHaveLength(1);
  });

  it('counts the bytes of every theme part ExcelJS reads, together (n12)', async () => {
    const options = limits({ themeBytes: 1000 });
    await expectLimit(
      () => parseXlsx(xlsx(ONE_CELL, '', [theme('xl/theme/theme1.xml', 1000)]), options),
      'themeBytes',
    );
    await expectLimit(
      () =>
        parseXlsx(
          xlsx(ONE_CELL, '', [
            theme('xl/theme/theme1.xml', 500),
            theme('xl/theme/theme2.xml', 500),
          ]),
          options,
        ),
      'themeBytes',
    );
    // a part ExcelJS does not read as a theme is not one
    const other = xlsx(ONE_CELL, '', [theme('xl/theme/theme_1.xml', 2000)]);
    expect(cellCount(await parseXlsx(other, options))).toBe(1);
  });

  it('counts text before the parse: shared strings, inline strings, formulas, document text', async () => {
    const shared: RawEntry = {
      name: 'xl/sharedStrings.xml',
      content: `<?xml version="1.0"?><sst xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">${'<si><t>abcdefghij</t></si>'.repeat(20)}</sst>`,
    };
    // the reader's own prototype: reading Workbook.prototype.xlsx would plant a reader on every workbook
    const reader = Object.getPrototypeOf(new ExcelJS.Workbook().xlsx) as ExcelJS.Xlsx;
    const spy = vi.spyOn(reader, 'load');
    // 200 characters of shared strings that no cell uses: ExcelJS still holds them
    await expectLimit(() => parseXlsx(xlsx(ONE_CELL, '', [shared]), limits({ text: 150 })), 'text');
    const formulas = `<sheetData><row r="1">${Array.from({ length: 20 }, (_, i) => `<c r="${String.fromCharCode(65 + i)}1"><f>SUM(A2:A20)</f></c>`).join('')}</row></sheetData>`;
    await expectLimit(() => parseXlsx(xlsx(formulas), limits({ text: 150 })), 'text');
    expect(spy).not.toHaveBeenCalled();
    spy.mockRestore();
    const words = `<w:p><w:r><w:t>${'w'.repeat(200)}</w:t></w:r></w:p>`;
    await expectLimit(() => parseDocx(docx(words), limits({ text: 150 })), 'text');
  });
});

/** A part no reader parses: custom XML with a document type declaration and non-ASCII names. */
const CUSTOM_XML: RawEntry = {
  name: 'customXml/item1.xml',
  content:
    '<?xml version="1.0"?><!DOCTYPE données [<!ENTITY a "b">]><données><élément>&a;</élément></données>',
};

/** An image whose name is not ASCII, as a UTF-8 flagged entry. */
const media = (folder: string): RawEntry => ({
  name: `${folder}/media/Größe.png`,
  content: 'png',
  flags: 0x0800,
});

const PARAGRAPHS =
  '<w:p><w:r><w:t>Rent is due monthly.</w:t></w:r></w:p><w:p><w:r><w:t>Term</w:t></w:r></w:p>';

const STAMP = {
  versionId: 2,
  fileId: 9,
  fileName: 'Größe.xlsx',
  label: 'Main version 2',
  sha256: 'ab',
  downloadedAt: '2026-12-10',
};

/** Every part written as a streaming writer writes it, sizes in a ZIP64 field. */
const streamed = (parts: RawEntry[]): Buffer =>
  buildZip(parts.map((part) => ({ ...part, streamedZip64: {} })));

describe('8. ordinary files are not refused (second review, group D)', () => {
  it('reads a part that starts with a byte order mark (n05)', async () => {
    const bom = '﻿';
    const [types, rels, document] = documentParts(PARAGRAPHS);
    const file = buildZip([types, rels, { ...document, content: bom + String(document.content) }]);
    expect((await parseDocx(file)).blocks).toHaveLength(2);
    const edited = await applyParagraphEdits(file, [{ index: 0, text: 'Rent is due weekly.' }]);
    expect((await parseDocx(edited)).blocks[0].text).toBe('Rent is due weekly.');
    const sheet = { name: 'xl/worksheets/sheet1.xml', content: bom + worksheet(ONE_CELL) };
    const book = buildZip(
      oneSheet(ONE_CELL).map((part) => (part.name === sheet.name ? sheet : part)),
    );
    expect(cellCount(await parseXlsx(book))).toBe(1);
  });

  it('reads 40 sheets formatted to the last column, clipping the spans only in the copy ExcelJS gets (n05)', async () => {
    const selectAll = worksheet(
      `<cols><col min="1" max="16384" width="9" customWidth="1"/></cols>${ONE_CELL}`,
    );
    const book = buildZip(workbookParts(Array.from({ length: 40 }, () => selectAll)));
    expect((await parseXlsx(book)).sheets).toHaveLength(40);
    const pkg = readWorkbook(book, DEFAULT_LIMITS);
    const forExcelJs = await JSZip.loadAsync(pkg.archive());
    const copy = await must(forExcelJs.file('xl/worksheets/sheet1.xml'), 'sheet').async('string');
    expect(copy).toContain('<col min="1" max="1" width="9" customWidth="1"/>');
    // the writers get the part as verified, and a patched file keeps the spans
    expect(pkg.text('xl/worksheets/sheet1.xml')).toContain('max="1"');
    expect(must(pkg.content('xl/worksheets/sheet1.xml'), 'sheet').toString()).toContain(
      'max="16384"',
    );
    const edited = await applyEdits(book, [{ kind: 'set', sheet: 'S1', addr: 'A1', input: '2' }]);
    const written = await must(
      (await JSZip.loadAsync(edited)).file('xl/worksheets/sheet1.xml'),
      'sheet',
    ).async('string');
    expect(written).toContain('max="16384"');
    // a span wholly past the cells is left out of ExcelJS's copy
    const past = xlsx(
      `<cols><col min="1" max="1" width="4"/><col min="3" max="9" width="9"/></cols>${ONE_CELL}`,
    );
    const clipped = await must(
      (await JSZip.loadAsync(readWorkbook(past, DEFAULT_LIMITS).archive())).file(
        'xl/worksheets/sheet1.xml',
      ),
      'sheet',
    ).async('string');
    expect(clipped).toContain('<cols><col min="1" max="1" width="4"/></cols>');
  });

  it('reads a stray cell at the last row beside another sheet (n05b)', async () => {
    const last = worksheet(
      '<sheetData><row r="1048576"><c r="A1048576"><v>1</v></c></row></sheetData>',
    );
    const book = buildZip(workbookParts([last, worksheet(ONE_CELL)]));
    expect(cellCount(await parseXlsx(book))).toBe(2);
  });

  it('reads an unescaped > in an attribute, which XML allows', async () => {
    const formats = '<numFmts count="1"><numFmt numFmtId="164" formatCode="[>100]0;0"/></numFmts>';
    const styled: RawEntry = {
      ...styles('<font/>'),
      content: String(styles('<font/>').content).replace('<fonts>', `${formats}<fonts>`),
    };
    expect(cellCount(await parseXlsx(xlsx(ONE_CELL, '', [styled])))).toBe(1);
  });

  it('carries a part no reader parses as verified bytes, never scanned and never given to a parser', async () => {
    const book = xlsx(ONE_CELL, '', [CUSTOM_XML]);
    expect(cellCount(await parseXlsx(book))).toBe(1);
    const pkg = readWorkbook(book, DEFAULT_LIMITS);
    expect((await JSZip.loadAsync(pkg.archive())).file(CUSTOM_XML.name)).toBeNull();
    expect(() => pkg.text(CUSTOM_XML.name)).toThrow(/invariant/);
    const kept = async (file: Buffer): Promise<string | undefined> =>
      (await JSZip.loadAsync(file)).file(CUSTOM_XML.name)?.async('string');
    const edited = await applyEdits(book, [{ kind: 'set', sheet: 'S1', addr: 'B1', input: '3' }]);
    expect(await kept(edited)).toBe(CUSTOM_XML.content);
    const stamped = await stampPackage(book, STAMP);
    expect((await readStamp(stamped))?.stamp.fileName).toBe('Größe.xlsx');
    expect(await kept(stamped)).toBe(CUSTOM_XML.content);
    const document = docx(PARAGRAPHS, [CUSTOM_XML]);
    expect((await parseDocx(document)).blocks).toHaveLength(2);
    expect(await kept(await applyParagraphEdits(document, [{ index: 1, text: 'Length' }]))).toBe(
      CUSTOM_XML.content,
    );
    // a part a reader parses is still scanned: a worksheet with a declaration is refused
    const declared = xlsx(ONE_CELL, '', [{ ...CUSTOM_XML, name: 'xl/worksheets/sheet2.xml' }]);
    await expectInvalid(() => parseXlsx(declared), 'unsafe');
  });

  it('reads local headers a streaming writer wrote, with sizes in a ZIP64 field (n05)', async () => {
    expect(cellCount(await parseXlsx(streamed(oneSheet(ONE_CELL))))).toBe(1);
    expect((await parseDocx(streamed(documentParts(PARAGRAPHS)))).blocks).toHaveLength(2);
    // sizes given in the field must be the directory's
    const sheet = worksheet(ONE_CELL);
    const right = Buffer.byteLength(sheet);
    const parts = oneSheet(ONE_CELL).map((part) =>
      part.name === 'xl/worksheets/sheet1.xml'
        ? { ...part, streamedZip64: { sizes: [right + 1, 0] as [number, number] } }
        : part,
    );
    await expectInvalid(() => parseXlsx(buildZip(parts)), 'damaged');
  });

  it('reads a Unicode Path field that spells the name as the header does, as JSZip writes it (n05b)', async () => {
    const zip = await JSZip.loadAsync(buildZip([...oneSheet(ONE_CELL), media('xl')]));
    const rewritten = await zip.generateAsync({ type: 'nodebuffer', compression: 'DEFLATE' });
    // JSZip wrote the field: the name is in each header twice, as its name and in the field
    const name = Buffer.from('xl/media/Größe.png', 'utf8');
    let copies = 0;
    for (let at = rewritten.indexOf(name); at >= 0; at = rewritten.indexOf(name, at + 1)) copies++;
    expect(copies).toBe(4);
    // a field that spells another name is still refused
    const other = Buffer.from(
      rewritten.toString('latin1').replace(/(up.{7}xl\/media\/Gr)/s, (m) => m.replace('Gr', 'Xr')),
      'latin1',
    );
    await expectInvalid(() => parseXlsx(other), 'unsafe');
    expect(cellCount(await parseXlsx(rewritten))).toBe(1);
  });

  it('accepts what every writer writes from an accepted file, names that are not ASCII included (n05b)', async () => {
    const book = buildZip([...oneSheet(ONE_CELL), media('xl'), CUSTOM_XML]);
    const branch = buildZip([
      ...oneSheet('<sheetData><row r="1"><c r="A1"><v>7</v></c></row></sheetData>'),
      media('xl'),
    ]);
    const grown = buildZip([
      ...workbookParts([worksheet(ONE_CELL), worksheet(ONE_CELL)]),
      media('xl'),
    ]);
    const merge = async (main: Buffer, draft: Buffer): Promise<Buffer> => {
      const [b, m, d] = await Promise.all(
        [book, main, draft].map((file) => xlsxEngine.parse(file)),
      );
      return (await xlsxEngine.merge(b, m, d, {}).write({ base: book, main, branch: draft }))
        .buffer;
    };
    const workbooks: Array<[string, Buffer]> = [
      [
        'applyEdits',
        await applyEdits(book, [{ kind: 'set', sheet: 'S1', addr: 'B1', input: '3' }]),
      ],
      [
        'applyEdits, a row inserted',
        await applyEdits(book, [{ kind: 'insertRow', sheet: 'S1', row: 1 }]),
      ],
      ['recalcXlsx', await recalcXlsx(book)],
      ['stampPackage', await stampPackage(book, STAMP)],
      ['merge, patched', await merge(book, branch)],
      ['merge, rebuilt', await merge(book, grown)],
    ];
    for (const [writer, file] of workbooks) {
      await expect(parseXlsx(file), writer).resolves.toBeTruthy();
    }
    const document = buildZip([...documentParts(PARAGRAPHS), media('word'), CUSTOM_XML]);
    const draft = await applyParagraphEdits(document, [{ index: 0, text: 'Rent is due weekly.' }]);
    const [b, m, d] = await Promise.all(
      [document, document, draft].map((file) => docxEngine.parse(file)),
    );
    const documents: Array<[string, Buffer]> = [
      ['applyParagraphEdits', draft],
      ['redlineDocx', await redlineDocx(document, draft, 'Größe', new Date('2026-12-10'))],
      ['stampPackage', await stampPackage(document, STAMP)],
      [
        'merge',
        (
          await docxEngine
            .merge(b, m, d, {})
            .write({ base: document, main: document, branch: draft })
        ).buffer,
      ],
    ];
    for (const [writer, file] of documents) {
      await expect(parseDocx(file), writer).resolves.toBeTruthy();
      expect((await readStamp(await stampPackage(file, STAMP)))?.stamp.versionId, writer).toBe(2);
    }
  });
});
