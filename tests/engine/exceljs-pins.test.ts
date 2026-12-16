/**
 * The workbook guard depends on ExcelJS 4.4's internals in three ways, each
 * pinned here so that an upgrade that changes them fails a test instead of
 * opening a gap:
 *
 * 1. which parts ExcelJS's reader parses, found by its own part names and
 *    patterns in `lib/xlsx/xlsx.js` (`workbookReads` and the worksheet and
 *    theme patterns in `xlsx/size-check.ts` copy them);
 * 2. how it reads a defined name's ranges (`DefinedNameXform`, imported by
 *    deep path), and how it decodes a range (`colCache.decodeEx`, likewise),
 *    which `definedNameCells` uses to count the cells it will create;
 * 3. that it builds a column for every column a `<col>` span covers, which
 *    is why spans are clipped in the copy it gets.
 */
import { readFileSync } from 'node:fs';
import { createRequire } from 'node:module';
import ExcelJS from 'exceljs';
import colCache from 'exceljs/lib/utils/col-cache';
import DefinedNameXform from 'exceljs/lib/xlsx/xform/book/defined-name-xform';
import JSZip from 'jszip';
import { describe, expect, it } from 'vitest';
import {
  definedNameCells,
  decoyPart,
  EXCELJS_PART_PATTERNS,
  THEME_PART,
  WORKSHEET_PART,
  workbookReads,
} from '../../src/engine/xlsx/size-check';

const require = createRequire(import.meta.url);

/** ExcelJS's reader, as source. */
const loader = readFileSync(require.resolve('exceljs/lib/xlsx/xlsx.js'), 'utf8');

/** Each part name ExcelJS's reader matches exactly, with an example the guard must read. */
const NAMES = [
  '_rels/.rels',
  'xl/workbook.xml',
  'xl/_rels/workbook.xml.rels',
  'xl/sharedStrings.xml',
  'xl/styles.xml',
  'docProps/app.xml',
  'docProps/core.xml',
];

/** Each pattern ExcelJS's reader matches part names with, and a name it matches. */
const PATTERNS: Array<[string, string]> = [
  ['xl\\/media\\/', 'xl/media/image1.png'],
  ['xl\\/theme\\/([a-zA-Z0-9]+)[.]xml', 'xl/theme/theme1.xml'],
  ['xl\\/worksheets\\/sheet(\\d+)[.]xml', 'xl/worksheets/sheet1.xml'],
  ['xl\\/worksheets\\/_rels\\/sheet(\\d+)[.]xml.rels', 'xl/worksheets/_rels/sheet1.xml.rels'],
  ['xl\\/media\\/([a-zA-Z0-9]+[.][a-zA-Z0-9]{3,4})$', 'xl/media/image1.png'],
  ['xl\\/drawings\\/([a-zA-Z0-9]+)[.]xml', 'xl/drawings/drawing1.xml'],
  ['xl\\/(comments\\d+)[.]xml', 'xl/comments1.xml'],
  ['xl\\/tables\\/(table\\d+)[.]xml', 'xl/tables/table1.xml'],
  ['xl\\/drawings\\/_rels\\/([a-zA-Z0-9]+)[.]xml[.]rels', 'xl/drawings/_rels/drawing1.xml.rels'],
  ['xl\\/drawings\\/(vmlDrawing\\d+)[.]vml', 'xl/drawings/vmlDrawing1.vml'],
];

describe("ExcelJS's reader parses the parts the guard scans, and no others", () => {
  it('matches exactly the part names pinned here', () => {
    const cases = [...loader.matchAll(/case '([^']+)':/g)].map((match) => match[1]);
    expect(cases.toSorted()).toEqual(NAMES.toSorted());
  });

  it('matches part names with exactly the patterns pinned here', () => {
    const found = new Set(
      [...loader.matchAll(/entryName\.match\(\/((?:[^/\\\n]|\\.)+)\/\)/g)].map((match) => match[1]),
    );
    expect([...found].toSorted()).toEqual(
      [...new Set(PATTERNS.map(([source]) => source))].toSorted(),
    );
  });

  it.each(
    [...NAMES, ...PATTERNS.map(([, example]) => example)].filter((name) =>
      /\.(xml|rels|vml)$/.test(name),
    ),
  )('the guard scans %s', (name) => {
    expect(workbookReads(name)).toBe(true);
  });

  it("copies ExcelJS's patterns as they are, and anchors the worksheet and theme ones", () => {
    expect(EXCELJS_PART_PATTERNS.map((pattern) => pattern.source).toSorted()).toEqual(
      PATTERNS.map(([source]) => source).toSorted(),
    );
    expect(WORKSHEET_PART.test('a/xl/worksheets/sheet1.xml')).toBe(false);
    expect(THEME_PART.test('a/xl/theme/theme1.xml')).toBe(false);
  });

  // ExcelJS would read these as the workbook's own parts though they are elsewhere (the server's tenth look)
  it.each(PATTERNS.map(([, example]) => example))(
    'a decoy of %s is refused, the part itself is not',
    (name) => {
      expect(decoyPart(name)).toBe(false);
      expect(decoyPart(`a/${name}`)).toBe(true);
    },
  );
});

describe("ExcelJS's own code counts a defined name's cells", () => {
  it('reads ranges with DefinedNameXform and decodes them with colCache', () => {
    const xform = new DefinedNameXform();
    xform.parseOpen({ name: 'definedName', attributes: {} });
    xform.parseText("'Übersicht €'!$A$1:$B$3,S2!$C$4");
    xform.parseClose('definedName');
    expect(xform.model.ranges).toEqual(["'Übersicht €'!$A$1:$B$3", 'S2!$C$4']);
    expect(colCache.decodeEx("'Übersicht €'!$A$1:$B$3")).toMatchObject({
      top: 1,
      left: 1,
      bottom: 3,
      right: 2,
    });
    expect(definedNameCells("'Übersicht €'!$A$1:$B$3,S2!$C$4")).toBe(7);
  });
});

describe('ExcelJS builds a column for every column a span covers', () => {
  it('so a span is clipped in the copy it gets', async () => {
    const zip = new JSZip();
    const book = new ExcelJS.Workbook();
    book.addWorksheet('S').getCell('A1').value = 1;
    const written = await JSZip.loadAsync(await book.xlsx.writeBuffer());
    for (const name of Object.keys(written.files)) {
      const file = written.file(name);
      if (!file) continue;
      let content = await file.async('string');
      if (name === 'xl/worksheets/sheet1.xml')
        content = content.replace(
          '<sheetData>',
          '<cols><col min="1" max="300" width="9" customWidth="1"/></cols><sheetData>',
        );
      zip.file(name, content);
    }
    const read = new ExcelJS.Workbook();
    // ExcelJS declares its own Buffer type, narrower than Node's
    await read.xlsx.load(
      (await zip.generateAsync({ type: 'nodebuffer' })) as unknown as ExcelJS.Buffer,
    );
    expect(read.getWorksheet('S')?.columns?.length).toBe(300);
  });
});
