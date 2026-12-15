/**
 * A macro-enabled workbook (.xlsm), built by hand: its macros are a binary
 * part, xl/vbaProject.bin, that the engine never reads. Every writer must
 * carry it byte for byte, with the relationship and content types that make
 * Excel load it.
 */
import { inflateRawSync } from 'node:zlib';
import { describe, expect, it } from 'vitest';
import { DEFLATED, findDirectory, readEntries } from '../../src/engine/common/zip';
import { readStamp, stampPackage } from '../../src/engine/stamp';
import { xlsxEngine } from '../../src/engine/xlsx/engine';
import { applyEditsDetailed, recalcXlsxDetailed } from '../../src/engine/xlsx/write';
import { workbookParts, worksheet } from './builders/packages';
import { buildZip, type RawEntry } from './builders/zip';

const MACRO_WORKBOOK = 'application/vnd.ms-excel.sheet.macroEnabled.main+xml';
const VBA_PROJECT = 'application/vnd.ms-office.vbaProject';
const VBA_RELATIONSHIP = 'http://schemas.microsoft.com/office/2006/relationships/vbaProject';

/** Bytes standing in for a compiled VBA project: a compound-file header, then every byte value. */
const PROJECT = Buffer.concat([
  Buffer.from([0xd0, 0xcf, 0x11, 0xe0, 0xa1, 0xb1, 0x1a, 0xe1]),
  Buffer.from(Array.from({ length: 4096 }, (_, i) => (i * 37) % 256)),
]);

const SHEET = worksheet(
  '<sheetData><row r="1"><c r="A1"><v>2</v></c><c r="B1"><f>A1*3</f><v>6</v></c></row><row r="2"><c r="A2"><v>5</v></c></row></sheetData>',
);

function macroWorkbook(sheets = [SHEET, SHEET], extra: RawEntry[] = []): Buffer {
  const parts: RawEntry[] = workbookParts(sheets).map((entry) => {
    const text = String(entry.content);
    if (entry.name === '[Content_Types].xml')
      return {
        ...entry,
        content: text
          .replace(
            'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml',
            MACRO_WORKBOOK,
          )
          .replace(
            '<Default Extension="xml"',
            `<Default Extension="bin" ContentType="${VBA_PROJECT}"/><Default Extension="xml"`,
          ),
      };
    if (entry.name === 'xl/_rels/workbook.xml.rels')
      return {
        ...entry,
        content: text.replace(
          '</Relationships>',
          `<Relationship Id="rId90" Type="${VBA_RELATIONSHIP}" Target="vbaProject.bin"/></Relationships>`,
        ),
      };
    return entry;
  });
  return buildZip([...parts, { name: 'xl/vbaProject.bin', content: PROJECT }, ...extra]);
}

function part(bytes: Buffer, name: string): Buffer | undefined {
  const entry = readEntries(bytes, findDirectory(bytes)).find(
    (candidate) => candidate.name === name,
  );
  if (!entry) return undefined;
  const stored = bytes.subarray(entry.dataStart, entry.dataEnd);
  return entry.method === DEFLATED ? inflateRawSync(stored) : Buffer.from(stored);
}

/** The macros are there, unchanged, and Excel would load them. */
function expectMacrosKept(bytes: Buffer): void {
  expect(part(bytes, 'xl/vbaProject.bin')?.equals(PROJECT)).toBe(true);
  const rels = String(part(bytes, 'xl/_rels/workbook.xml.rels'));
  expect(rels).toMatch(
    new RegExp(
      `Type="${VBA_RELATIONSHIP}"[^>]*Target="(/xl/)?vbaProject.bin"|Target="(/xl/)?vbaProject.bin"[^>]*Type="${VBA_RELATIONSHIP}"`,
    ),
  );
  const types = String(part(bytes, '[Content_Types].xml'));
  expect(types).toContain(MACRO_WORKBOOK);
  expect(types).toMatch(
    new RegExp(`(Extension="bin"|PartName="/xl/vbaProject.bin")[^>]*ContentType="${VBA_PROJECT}"`),
  );
}

describe('a macro-enabled workbook keeps its macros through every writer', () => {
  const file = macroWorkbook();

  it('is read', async () => {
    const model = await xlsxEngine.parse(file);
    expect(model.sheets.map((sheet) => sheet.name)).toEqual(['S1', 'S2']);
    expectMacrosKept(file);
  });

  it('a typed cell', async () => {
    const out = await applyEditsDetailed(file, [
      { kind: 'set', sheet: 'S1', addr: 'A2', input: '7' },
    ]);
    expect(out.writer).toBe('patch');
    expectMacrosKept(out.buffer);
  });

  it('an inserted row', async () => {
    const out = await applyEditsDetailed(file, [{ kind: 'insertRow', sheet: 'S1', row: 2 }]);
    expectMacrosKept(out.buffer);
  });

  it('a recalculation', async () => {
    expectMacrosKept((await recalcXlsxDetailed(file)).buffer);
  });

  it('a stamp', async () => {
    const stamped = await stampPackage(file, {
      versionId: 1,
      fileId: 1,
      fileName: 'macros.xlsm',
      label: 'Main version 1',
      sha256: 'ab',
      downloadedAt: '2026-12-10',
    });
    expect(await readStamp(stamped)).not.toBeNull();
    expectMacrosKept(stamped);
  });

  it('a merge written by the patch writer', async () => {
    const draft = await applyEditsDetailed(file, [
      { kind: 'set', sheet: 'S2', addr: 'A2', input: '9' },
    ]);
    const [base, main, branch] = await Promise.all(
      [file, file, draft.buffer].map((bytes) => xlsxEngine.parse(bytes)),
    );
    const merged = xlsxEngine.merge(base, main, branch, {});
    const out = await merged.write({ base: file, main: file, branch: draft.buffer });
    expect(out.writer).toBe('patch');
    expect(merged.selfCheck(await xlsxEngine.parse(out.buffer)).ok).toBe(true);
    expectMacrosKept(out.buffer);
  });

  it('a merge where the draft adds a sheet, which the patch writer brings in', async () => {
    const draft = macroWorkbook([SHEET, SHEET, SHEET]);
    const [base, main, branch] = await Promise.all(
      [file, file, draft].map((bytes) => xlsxEngine.parse(bytes)),
    );
    const merged = xlsxEngine.merge(base, main, branch, {});
    const out = await merged.write({ base: file, main: file, branch: draft });
    expect(out.writer).toBe('patch');
    expect(merged.selfCheck(await xlsxEngine.parse(out.buffer)).ok).toBe(true);
    expectMacrosKept(out.buffer);
  });

  it('a merge written by the rebuild writer', async () => {
    // the draft adds a sheet with a link of its own, which the patch writer does not bring in
    const draft = macroWorkbook(
      [SHEET, SHEET, SHEET],
      [
        {
          name: 'xl/worksheets/_rels/sheet3.xml.rels',
          content:
            '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rIdLink" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink" Target="https://example.com/" TargetMode="External"/></Relationships>',
        },
      ],
    );
    const [base, main, branch] = await Promise.all(
      [file, file, draft].map((bytes) => xlsxEngine.parse(bytes)),
    );
    const merged = xlsxEngine.merge(base, main, branch, {});
    const out = await merged.write({ base: file, main: file, branch: draft });
    expect(out.writer).toBe('rebuild');
    expect(merged.selfCheck(await xlsxEngine.parse(out.buffer)).ok).toBe(true);
    expectMacrosKept(out.buffer);
  });
});
