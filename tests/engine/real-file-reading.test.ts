/**
 * Workbooks Excel opens that the engine failed to read (the real-file run
 * r17): each fixture rebuilds, in a few parts, the feature of a real file.
 *
 * - F1: a formula cell with a date format whose cached result is text or an
 *   error (ExcelJS makes an invalid date of it), and a number a date cannot
 *   hold. The cell keeps its stored value; the workbook is never refused.
 * - F5: parts ExcelJS cannot read: a table whose filter buttons are hidden
 *   and whose columns have calculated formulas, a chart's own drawing (shapes
 *   drawn on a chart, `c:userShapes`), and legacy VML with Excel's unclosed
 *   `<br>`. ExcelJS is given the workbook without them; they are carried as
 *   they are, byte for byte.
 * - F6: the cell limit counts the cells a sheet stores, not the cells of a
 *   data validation's range or a defined name's range, which ExcelJS is not
 *   given; a merged range, which ExcelJS fills cell by cell, is still bounded.
 */
import ExcelJS from 'exceljs';
import JSZip from 'jszip';
import { describe, expect, it } from 'vitest';
import { DEFAULT_LIMITS, EngineLimitError, type Limits } from '../../src/engine/common/limits';
import { xlsxEngine } from '../../src/engine/xlsx/engine';
import { parseXlsx } from '../../src/engine/xlsx/parse';
import { cellKey, type Workbook } from '../../src/engine/xlsx/types';
import { applyEdits } from '../../src/engine/xlsx/write';
import { must } from '../helpers';

/** A workbook ExcelJS writes, with its cached values as given (no recalculation). */
async function excelBook(build: (workbook: ExcelJS.Workbook) => void): Promise<Buffer> {
  const workbook = new ExcelJS.Workbook();
  build(workbook);
  return Buffer.from(await workbook.xlsx.writeBuffer());
}

/** The file with some parts changed or added: each function gets the part's text, if any. */
async function withParts(
  file: Buffer,
  changes: Record<string, (xml: string | undefined) => string>,
): Promise<Buffer> {
  const zip = await JSZip.loadAsync(file);
  for (const [name, change] of Object.entries(changes))
    zip.file(name, change(await zip.file(name)?.async('string')));
  return zip.generateAsync({ type: 'nodebuffer', compression: 'DEFLATE' });
}

/** A part's bytes. */
async function partOf(file: Buffer, name: string): Promise<Buffer | undefined> {
  return (await JSZip.loadAsync(file)).file(name)?.async('nodebuffer');
}

/** A cell's value in a parsed workbook. */
function valueAt(model: Workbook, sheet: string, r: number, c: number): unknown {
  const found = must(
    model.sheets.find((one) => one.name === sheet),
    `a sheet named ${sheet}`,
  );
  return found.cells[cellKey(r, c)]?.value;
}

/**
 * Main types into one empty cell, the draft into another; the three-way merge
 * written. The written file and the merge's self-check are returned.
 */
async function mergedEdits(base: Buffer, sheet: string): Promise<{ written: Buffer; ok: boolean }> {
  const main = await applyEdits(base, [{ kind: 'set', sheet, addr: 'H40', input: 'main' }]);
  const draft = await applyEdits(base, [{ kind: 'set', sheet, addr: 'I41', input: 'draft' }]);
  const [baseModel, mainModel, draftModel] = await Promise.all(
    [base, main, draft].map((file) => parseXlsx(file)),
  );
  expect(xlsxEngine.diff(baseModel, mainModel).counts.changes).toBeGreaterThan(0);
  const merged = xlsxEngine.merge(baseModel, mainModel, draftModel, {});
  expect(merged.unresolved).toHaveLength(0);
  const { buffer } = await merged.write({ base, main, branch: draft });
  const back = await parseXlsx(buffer);
  expect(valueAt(back, sheet, 40, 8)).toBe('main');
  expect(valueAt(back, sheet, 41, 9)).toBe('draft');
  return { written: buffer, ok: merged.selfCheck(back).ok };
}

/** SNS Activity Tracker F2 and HRA Spreadsheet J2, in one sheet. */
const tracker = () =>
  excelBook((workbook) => {
    const sheet = workbook.addWorksheet('Summary');
    sheet.getCell('A1').value = 'Winter';
    // =IF(A1="Summer",#REF!,#REF!) formatted mm-dd-yy: Excel caches the error
    sheet.getCell('B1').value = {
      formula: 'IF(A1="Summer",#REF!,#REF!)',
      result: { error: '#REF!' },
    } as ExcelJS.CellFormulaValue;
    // a text result in a date format
    sheet.getCell('C1').value = {
      formula: 'IF(A1="Winter","not yet","")',
      result: 'not yet',
    } as ExcelJS.CellFormulaValue;
    // a number past the last date a JavaScript date holds
    sheet.getCell('D1').value = 1e20;
    // a real date, to show dates still read as dates
    sheet.getCell('E1').value = { formula: 'DATE(2026,12,14)', result: 46370 };
    for (const address of ['B1', 'C1', 'D1', 'E1']) sheet.getCell(address).numFmt = 'mm-dd-yy';
  });

describe('F1: a date-formatted cell whose stored value is not a date', () => {
  it('keeps the text, the error and the number as the file stores them', async () => {
    const model = await parseXlsx(await tracker());
    expect(valueAt(model, 'Summary', 1, 2)).toEqual({ error: '#REF!' });
    expect(valueAt(model, 'Summary', 1, 3)).toBe('not yet');
    expect(valueAt(model, 'Summary', 1, 4)).toBe(1e20);
    expect(valueAt(model, 'Summary', 1, 5)).toEqual({ date: '2026-12-14T00:00:00.000Z' });
  });

  it('diffs and merges such a workbook', async () => {
    const { ok } = await mergedEdits(await tracker(), 'Summary');
    expect(ok).toBe(true);
  });
});

/** A sheet of a few cells: the base most fixtures below add a part to. */
const smallBook = () =>
  excelBook((workbook) => {
    const sheet = workbook.addWorksheet('Calc');
    sheet.addRows([
      ['Land use', 'Area'],
      ['Arable', 12],
      ['Woodland', 3],
    ]);
  });

const CONTENT_TYPES = '[Content_Types].xml';
const SHEET = 'xl/worksheets/sheet1.xml';
const SHEET_RELS = 'xl/worksheets/_rels/sheet1.xml.rels';
const MAIN = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main';
const RELS = 'http://schemas.openxmlformats.org/package/2006/relationships';
const OFFICE = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';

/** The content types with an override for `part`. */
const override = (part: string, type: string) => (xml: string | undefined) =>
  must(xml, 'content types').replace(
    '</Types>',
    `<Override PartName="/${part}" ContentType="${type}"/></Types>`,
  );

/** The sheet's relationships with one more. */
const related = (id: string, type: string, target: string) => (xml: string | undefined) =>
  (
    xml ?? `<?xml version="1.0" encoding="UTF-8"?><Relationships xmlns="${RELS}"></Relationships>`
  ).replace(
    '</Relationships>',
    `<Relationship Id="${id}" Type="${OFFICE}/${type}" Target="${target}"/></Relationships>`,
  );

/** A note's box, written by Excel as HTML-like VML: an unclosed <br> in its text (regulatory-relief-tool vmlDrawing6). */
const withLegacyVml = async () => {
  const noted = await excelBook((workbook) => {
    const sheet = workbook.addWorksheet('Calc');
    sheet.addRows([
      ['Land use', 'Area'],
      ['Arable', 12],
    ]);
    sheet.getCell('B2').note = 'Hectares';
  });
  const zip = await JSZip.loadAsync(noted);
  const vml = must(
    Object.keys(zip.files).find((name) => /^xl\/drawings\/vmlDrawing\d+\.vml$/.test(name)),
    'the note box',
  );
  const legacy = must(await zip.file(vml)?.async('string'), 'the vml').replace(
    '</x:ClientData>',
    `</x:ClientData><v:textbox><div style='text-align:center'><font face="Verdana">Proportional <br>
    </font></div></v:textbox>`,
  );
  return { file: await withParts(noted, { [vml]: () => legacy }), vml, legacy };
};

describe('F5: parts ExcelJS cannot read are carried, not refused', () => {
  /**
   * Nutrient Calculator table8: every filter button hidden, and a column with
   * a calculated formula, which ExcelJS's table reader stops at, so it finds
   * fewer columns than filter settings (table-xform.js:101).
   */
  const TABLE =
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><table xmlns="${MAIN}" id="1" name="Land" displayName="Land" ref="A1:B3" totalsRowShown="0">` +
    '<autoFilter ref="A1:B3"><filterColumn colId="0" hiddenButton="1"/><filterColumn colId="1" hiddenButton="1"/></autoFilter>' +
    '<tableColumns count="2"><tableColumn id="1" name="Land use"><calculatedColumnFormula>UPPER(A2)</calculatedColumnFormula></tableColumn><tableColumn id="2" name="Area"/></tableColumns>' +
    '<tableStyleInfo name="TableStyleLight15" showFirstColumn="0" showLastColumn="0" showRowStripes="1" showColumnStripes="0"/></table>';

  const withTable = async () =>
    withParts(await smallBook(), {
      'xl/tables/table1.xml': () => TABLE,
      [CONTENT_TYPES]: override(
        'xl/tables/table1.xml',
        'application/vnd.openxmlformats-officedocument.spreadsheetml.table+xml',
      ),
      [SHEET_RELS]: related('rIdT1', 'table', '../tables/table1.xml'),
      [SHEET]: (xml) =>
        must(xml, 'sheet').replace(
          '</worksheet>',
          '<tableParts count="1"><tablePart r:id="rIdT1"/></tableParts></worksheet>',
        ),
    });

  it('reads a workbook whose table hides its filter buttons, and keeps the table', async () => {
    const file = await withTable();
    const model = await parseXlsx(file);
    expect(model.tables?.map((table) => table.name)).toEqual(['Land']);
    expect(valueAt(model, 'Calc', 2, 2)).toBe(12);
    const { written, ok } = await mergedEdits(file, 'Calc');
    expect(ok).toBe(true);
    expect(await partOf(written, 'xl/tables/table1.xml')).toEqual(Buffer.from(TABLE));
  });

  /** SCM Planning Template drawing2: shapes drawn on a chart, which ExcelJS reads as no drawing at all. */
  const USER_SHAPES =
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><c:userShapes xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart"><cdr:relSizeAnchor xmlns:cdr="http://schemas.openxmlformats.org/drawingml/2006/chartDrawing"><cdr:from><cdr:x>0.1</cdr:x><cdr:y>0.1</cdr:y></cdr:from><cdr:to><cdr:x>0.4</cdr:x><cdr:y>0.2</cdr:y></cdr:to><cdr:sp macro="" textlink=""><cdr:nvSpPr><cdr:cNvPr id="2" name="TextBox 1"/><cdr:cNvSpPr txBox="1"/></cdr:nvSpPr><cdr:spPr/></cdr:sp></cdr:relSizeAnchor></c:userShapes>';
  const USER_SHAPES_RELS = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="${RELS}"></Relationships>`;

  it('reads a workbook with a chart drawing ExcelJS cannot read, and keeps it', async () => {
    const file = await withParts(await smallBook(), {
      'xl/drawings/drawing2.xml': () => USER_SHAPES,
      'xl/drawings/_rels/drawing2.xml.rels': () => USER_SHAPES_RELS,
      [CONTENT_TYPES]: override(
        'xl/drawings/drawing2.xml',
        'application/vnd.openxmlformats-officedocument.drawingml.chartshapes+xml',
      ),
    });
    const model = await parseXlsx(file);
    expect(valueAt(model, 'Calc', 3, 1)).toBe('Woodland');
    const { written } = await mergedEdits(file, 'Calc');
    expect(await partOf(written, 'xl/drawings/drawing2.xml')).toEqual(Buffer.from(USER_SHAPES));
    expect(await partOf(written, 'xl/drawings/_rels/drawing2.xml.rels')).toEqual(
      Buffer.from(USER_SHAPES_RELS),
    );
  });

  it('reads a workbook whose legacy VML has an unclosed <br>, keeps its notes and the part', async () => {
    const { file, vml, legacy } = await withLegacyVml();
    const model = await parseXlsx(file);
    expect(model.sheets[0].notes).toEqual({ [cellKey(2, 2)]: 'Hectares' });
    const { written, ok } = await mergedEdits(file, 'Calc');
    expect(ok).toBe(true);
    expect(await partOf(written, vml)).toEqual(Buffer.from(legacy));
  });

  it('still refuses a worksheet that is not well-formed XML', async () => {
    const broken = await withParts(await smallBook(), {
      [SHEET]: (xml) => must(xml, 'sheet').replace('</sheetData>', '<br></sheetData>'),
    });
    await expect(parseXlsx(broken)).rejects.toMatchObject({ code: 'damaged' });
  });
});

/**
 * Knowledge assets register: a few cells, data validation down whole
 * columns (G2:G1048576) and over the whole sheet, and a defined name over
 * the whole sheet, which ExcelJS would expand cell by cell.
 */
const register = async (rows: number) => {
  const file = await excelBook((workbook) => {
    const sheet = workbook.addWorksheet('Register');
    for (let r = 1; r <= rows; r++) sheet.getCell(r, 1).value = `asset ${r}`;
  });
  return withParts(file, {
    [SHEET]: (xml) =>
      must(xml, 'sheet').replace(
        '</sheetData>',
        '</sheetData><dataValidations count="2"><dataValidation type="list" allowBlank="1" sqref="G2:G1048576 K22:K1048576"><formula1>"Yes,No"</formula1></dataValidation><dataValidation type="whole" sqref="A1:XFD1048576"><formula1>0</formula1></dataValidation></dataValidations>',
      ),
    'xl/workbook.xml': (xml) =>
      must(xml, 'workbook').replace(
        '</workbook>',
        '<definedNames><definedName name="Everything">Register!$A$1:$XFD$1048576</definedName></definedNames></workbook>',
      ),
  });
};

const limited = (cells: number): Limits => ({ ...DEFAULT_LIMITS, cells });

describe('F6: the cell limit counts the cells a sheet stores', () => {
  it('reads a small workbook whose validation and names cover whole sheets', async () => {
    const model = await parseXlsx(await register(39));
    expect(Object.keys(model.sheets[0].cells)).toHaveLength(39);
    expect(model.names?.map((name) => name.name)).toEqual(['Everything']);
    const { ok } = await mergedEdits(await register(39), 'Register');
    expect(ok).toBe(true);
  });

  it('counts stored cells against the limit, and only them', async () => {
    const file = await register(39);
    expect((await parseXlsx(file, { limits: limited(39) })).sheets).toHaveLength(1);
    const refused = await parseXlsx(file, { limits: limited(38) }).catch((error: unknown) => error);
    expect(refused).toBeInstanceOf(EngineLimitError);
    expect(refused).toMatchObject({ code: 'cells', actual: 39 });
  });

  it('still bounds a merged range, which ExcelJS fills cell by cell', async () => {
    // chargeable-events: <mergeCell ref="AC3:XFD1048576"/>, 17 billion cells
    const file = await withParts(await register(3), {
      [SHEET]: (xml) =>
        must(xml, 'sheet').replace(
          '</sheetData>',
          '</sheetData><mergeCells count="1"><mergeCell ref="AC3:XFD1048576"/></mergeCells>',
        ),
    });
    const refused = await parseXlsx(file).catch((error: unknown) => error);
    expect(refused).toBeInstanceOf(EngineLimitError);
    expect((refused as EngineLimitError).actual).toBeGreaterThan(17e9);
    expect((refused as Error).message).toMatch(/merged/);
  });
});
