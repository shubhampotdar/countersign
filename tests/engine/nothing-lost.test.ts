/**
 * A write that loses parts says so (third review, item 11): the rebuild
 * writer names what it dropped in its notices, which the merge preview shows,
 * and the built-in check "Nothing is lost in writing" fails for it.
 */
import { readFileSync } from 'node:fs';
import { join } from 'node:path';
import JSZip from 'jszip';
import { describe, expect, it } from 'vitest';
import { xlsxChecks } from '../../src/engine/checks/xlsx-checks';
import { xlsxEngine } from '../../src/engine/xlsx/engine';
import { parseXlsx } from '../../src/engine/xlsx/parse';
import { lostParts, partInventory } from '../../src/engine/xlsx/parts';
import type { WorkbookModel } from '../../src/engine/xlsx/types';
import { applyEditsDetailed } from '../../src/engine/xlsx/write';
import { DEFAULT_LIMITS } from '../../src/engine/common/limits';
import { mergeWorkbooks } from '../../src/engine/xlsx/merge';
import { writeMergedXlsx } from '../../src/engine/xlsx/rebuild';
import { makeXlsx, must } from '../helpers';
import { applyEdit } from './builders/edits';
import { itemWorkbook } from './builders/items';

const real = (name: string): Buffer => readFileSync(join(__dirname, '../fixtures/real/xlsx', name));

const nothingLost = must(
  xlsxChecks.find((check) => check.key === 'xlsx.nothing-lost'),
  'the check',
);
const checkOf = (base: WorkbookModel, head: WorkbookModel) =>
  nothingLost.run({ kind: 'xlsx', base, head, diff: { sheets: [] } as never });

describe('counting what a package holds beyond its cells', () => {
  it('counts parts by kind and names the ones fewer after', () => {
    const before = partInventory([
      'xl/charts/chart1.xml',
      'xl/charts/chart2.xml',
      'xl/charts/_rels/chart1.xml.rels',
      'xl/pivotTables/pivotTable1.xml',
      'xl/vbaProject.bin',
      'xl/worksheets/sheet1.xml',
    ]);
    expect(before).toEqual({ charts: 2, 'pivot tables': 1, 'macro projects': 1 });
    expect(lostParts(before, { charts: 1, 'macro projects': 1 })).toEqual([
      '1 chart',
      '1 pivot table',
    ]);
    expect(lostParts(before, before)).toEqual([]);
  });
});

describe('a row edit', () => {
  const buf = real('simple-monthly-budget.xlsx');

  it('on a sheet with tables, a chart and extended rules is patched, and loses nothing', async () => {
    const base = await parseXlsx(buf);
    const sheet = base.sheets[0].name;
    const out = await applyEditsDetailed(buf, [{ kind: 'insertRow', sheet, row: 2 }]);
    expect(out.writer).toBe('patch');
    expect(out.lost).toBeUndefined();
    expect(checkOf(base, await parseXlsx(out.buffer)).status).toBe('passed');
  });

  it('passes when the patch writer kept everything', async () => {
    const charts = real('WithThreeCharts.xlsx');
    const base = await parseXlsx(charts);
    const out = await applyEditsDetailed(charts, [
      { kind: 'insertRow', sheet: base.sheets[0].name, row: 2 },
    ]);
    expect(out.writer).toBe('patch');
    expect(checkOf(base, await parseXlsx(out.buffer)).status).toBe('passed');
  });

  it('does not run on a model that was not read from a file', async () => {
    const base = await parseXlsx(buf);
    expect(checkOf(base, { sheets: base.sheets }).status).toBe('not-run');
  });
});

describe('a merge the rebuild writer writes', () => {
  it('names the lost parts in the notices the merge preview shows', async () => {
    const buf = real('WithThreeCharts.xlsx');
    const model = await parseXlsx(buf);
    // the draft deletes Sheet1, which the charts on the other sheets read: the patch writer does
    // not rewrite a chart's series
    const branch = applyEdit(model, { kind: 'deleteSheet', sheet: 0 });
    const merged = xlsxEngine.merge(model, model, branch, {});
    const out = await merged.write({ base: buf, main: buf, branch: buf });
    expect(out.writer).toBe('rebuild');
    expect(out.notices.join(' ')).toMatch(/It does not have .*charts? .*that Main’s file has/);
    expect(checkOf(model, await parseXlsx(out.buffer)).status).toBe('failed');
  });
});

describe('a column the draft appended', () => {
  it('is written by the patch writer, which keeps every part, and checks clean', async () => {
    const files = {
      base: await makeXlsx({
        S: [
          ['Item', 'Q1'],
          ['Rent', 10],
        ],
      }),
      main: await makeXlsx({
        S: [
          ['Item', 'Q1'],
          ['Rent', 12],
        ],
      }),
      branch: await makeXlsx({
        S: [
          ['Item', 'Q1', 'Q2'],
          ['Rent', 10, '=B2*2'],
        ],
      }),
    };
    const [base, main, branch] = await Promise.all([
      parseXlsx(files.base),
      parseXlsx(files.main),
      parseXlsx(files.branch),
    ]);
    const merged = xlsxEngine.merge(base, main, branch, {});
    const out = await merged.write(files);
    expect(out.reason).toBeUndefined();
    expect(out.writer).toBe('patch');
    const written = await parseXlsx(out.buffer);
    expect(written.sheets[0].cells['2:3']).toMatchObject({ formula: 'B2*2', value: 24 });
    expect(merged.selfCheck(written).residue).toEqual([]);
  });
});

/** The file as the rebuild writer writes it, with nothing changed. */
async function rebuilt(name: string) {
  const buf = real(name);
  const model = await parseXlsx(buf);
  const merged = mergeWorkbooks(model, model, model, {});
  const sources = { base: buf, main: buf, branch: buf };
  const written = await writeMergedXlsx(merged.model, merged.plan, sources, DEFAULT_LIMITS);
  return { model, written: await parseXlsx(written) };
}

describe('what lives inside a sheet', () => {
  it.each([
    ['NewStyleConditionalFormattings.xlsx', ['2 extended conditional format rules on “CF”']],
    ['FormulaEvalTestData_Copy.xlsx', ['1 hyperlink on “EverythingTests”']],
    ['right-to-left.xlsx', ['2 comment parts']],
  ])('%s: what the rebuild drops inside a sheet fails the check, by sheet', async (name, lost) => {
    const { model, written } = await rebuilt(name);
    expect(lostParts(must(model.parts, 'parts'), must(written.parts, 'parts'))).toEqual(
      expect.arrayContaining(lost),
    );
    const outcome = checkOf(model, written);
    expect(outcome.status).toBe('failed');
    for (const what of lost) expect(outcome.summary).toContain(what);
  });

  it('counts a print header only when it has text', async () => {
    // its sheets have <headerFooter> elements with nothing in them
    const model = await parseXlsx(real('FormulaEvalTestData_Copy.xlsx'));
    expect(
      Object.keys(must(model.parts, 'parts')).filter((key) => key.startsWith('print')),
    ).toEqual([]);
  });

  it('names a print header with text and a hyperlink the version after lacks', async () => {
    const tail =
      '<hyperlinks><hyperlink ref="A1" location="S!A1"/></hyperlinks><pageMargins left="0.7" right="0.7" top="0.75" bottom="0.75" header="0.3" footer="0.3"/><headerFooter><oddHeader>&amp;CBudget</oddHeader></headerFooter>';
    const before = await parseXlsx(itemWorkbook({ sheets: [{ name: 'S', rows: [[1]], tail }] }));
    const after = await parseXlsx(itemWorkbook({ sheets: [{ name: 'S', rows: [[1]] }] }));
    expect(lostParts(must(before.parts, 'parts'), must(after.parts, 'parts'))).toEqual([
      '1 hyperlink on “S”',
      '1 print header or footer on “S”',
    ]);
  });
});

/**
 * The draft of a workbook without Sheet3, which a validation list on Sheet2
 * reads in both: the patch writer does not rewrite what reads a removed sheet,
 * so the merge is rebuilt. Main is the zip with the list added.
 */
async function withoutSheet3(zip: JSZip): Promise<{ main: Buffer; draft: Buffer }> {
  const sheet = must(await zip.file('xl/worksheets/sheet2.xml')?.async('string'), 'sheet');
  const list =
    '<dataValidations count="1"><dataValidation type="list" allowBlank="1" sqref="H1"><formula1>Sheet3!$A$1:$A$2</formula1></dataValidation></dataValidations>';
  zip.file(
    'xl/worksheets/sheet2.xml',
    sheet.replace(
      /(?=<(?:hyperlinks|printOptions|pageMargins|pageSetup|headerFooter|drawing|legacyDrawing|tableParts|extLst)\b|<\/worksheet>)/,
      list,
    ),
  );
  const main = await zip.generateAsync({ type: 'nodebuffer' });
  const workbook = must(await zip.file('xl/workbook.xml')?.async('string'), 'workbook');
  zip.file('xl/workbook.xml', workbook.replace(/<sheet name="Sheet3"[^>]*\/>/, ''));
  return { main, draft: await zip.generateAsync({ type: 'nodebuffer' }) };
}

/** xlookup.xlsx with a data connection, a Power Query mashup and its dynamic-array metadata */
async function withQueries(): Promise<Buffer> {
  const zip = await JSZip.loadAsync(real('xlookup.xlsx'));
  zip.file(
    'xl/connections.xml',
    '<?xml version="1.0" encoding="UTF-8"?><connections xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><connection id="1" name="Query - Sales" type="5" refreshedVersion="8" saveData="1"><dbPr connection="Provider=Microsoft.Mashup.OleDb.1;Data Source=$Workbook$;Location=Sales" command="SELECT * FROM [Sales]"/></connection></connections>',
  );
  zip.file(
    'customXml/item1.xml',
    '<?xml version="1.0" encoding="UTF-8"?><DataMashup xmlns="http://schemas.microsoft.com/DataMashup">AAAAAA==</DataMashup>',
  );
  const rels = must(await zip.file('xl/_rels/workbook.xml.rels')?.async('string'), 'rels');
  zip.file(
    'xl/_rels/workbook.xml.rels',
    rels.replace(
      '</Relationships>',
      '<Relationship Id="rIdConn" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/connections" Target="connections.xml"/><Relationship Id="rIdItem" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/customXml" Target="../customXml/item1.xml"/></Relationships>',
    ),
  );
  const types = must(await zip.file('[Content_Types].xml')?.async('string'), 'types');
  zip.file(
    '[Content_Types].xml',
    types.replace(
      '</Types>',
      '<Override PartName="/xl/connections.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.connections+xml"/></Types>',
    ),
  );
  return zip.generateAsync({ type: 'nodebuffer' });
}

describe('the rebuild writer (fourth review, item 3)', () => {
  it('carries connections and custom XML, names what it drops, and not a sheet the draft deleted', async () => {
    const { main, draft } = await withoutSheet3(await JSZip.loadAsync(await withQueries()));
    const [b, m, d] = await Promise.all(
      [main, main, draft].map((bytes) => xlsxEngine.parse(bytes)),
    );
    const out = await xlsxEngine.merge(b, m, d, {}).write({ base: main, main, branch: draft });
    expect(out.writer).toBe('rebuild');
    const written = await JSZip.loadAsync(out.buffer);
    expect(written.file('xl/connections.xml')).not.toBeNull();
    expect(written.file('customXml/item1.xml')).not.toBeNull();
    const writtenRels = must(
      await written.file('xl/_rels/workbook.xml.rels')?.async('string'),
      'rels',
    );
    expect(writtenRels).toContain('Target="/xl/connections.xml"');
    expect(out.lost).toEqual([
      '1 cell metadata part (dynamic arrays, data types)',
      '1 array formula on “Sheet1”',
      '1 dynamic array cell on “Sheet1”',
    ]);
  });

  it('names sparklines, embedded objects and slicers it does not keep', async () => {
    const zip = await JSZip.loadAsync(real('xlookup.xlsx'));
    const X14 = 'http://schemas.microsoft.com/office/spreadsheetml/2009/9/main';
    const XM = 'http://schemas.microsoft.com/office/excel/2006/main';
    const R = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
    const sheet = must(await zip.file('xl/worksheets/sheet1.xml')?.async('string'), 'sheet');
    const sparklines = `<extLst><ext uri="{05C60535-1F16-4fd2-B633-F4F36F0B64E0}" xmlns:x14="${X14}"><x14:sparklineGroups xmlns:xm="${XM}"><x14:sparklineGroup><x14:sparklines><x14:sparkline><xm:f>Sheet1!A1:C1</xm:f><xm:sqref>D1</xm:sqref></x14:sparkline></x14:sparklines></x14:sparklineGroup></x14:sparklineGroups></ext></extLst>`;
    zip.file(
      'xl/worksheets/sheet1.xml',
      sheet.replace(/<extLst>[\s\S]*<\/extLst>|(?=<\/worksheet>)/, sparklines),
    );
    const rels =
      (await zip.file('xl/worksheets/_rels/sheet1.xml.rels')?.async('string')) ??
      '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"></Relationships>';
    zip.file(
      'xl/worksheets/_rels/sheet1.xml.rels',
      rels.replace(
        '</Relationships>',
        `<Relationship Id="rIdObj9" Type="${R}/oleObject" Target="../embeddings/oleObject1.bin"/><Relationship Id="rIdSl9" Type="http://schemas.microsoft.com/office/2007/relationships/slicer" Target="../slicers/slicer1.xml"/></Relationships>`,
      ),
    );
    zip.file('xl/embeddings/oleObject1.bin', 'object');
    zip.file(
      'xl/slicers/slicer1.xml',
      `<slicers xmlns="${X14}"><slicer name="S" cache="Slicer_S" caption="S"/></slicers>`,
    );
    const types = must(await zip.file('[Content_Types].xml')?.async('string'), 'types');
    zip.file(
      '[Content_Types].xml',
      types.replace(
        '</Types>',
        '<Default Extension="bin" ContentType="application/vnd.openxmlformats-officedocument.oleObject"/><Override PartName="/xl/slicers/slicer1.xml" ContentType="application/vnd.ms-excel.slicer+xml"/></Types>',
      ),
    );
    const { main, draft } = await withoutSheet3(zip);
    const [b, m, d] = await Promise.all(
      [main, main, draft].map((bytes) => xlsxEngine.parse(bytes)),
    );
    const out = await xlsxEngine.merge(b, m, d, {}).write({ base: main, main, branch: draft });
    expect(out.writer).toBe('rebuild');
    expect(out.lost).toEqual(
      expect.arrayContaining(['1 embedded object', '1 slicer', '1 sparkline on “Sheet1”']),
    );
  });

  it('names a part of a kind nobody listed by its content type', async () => {
    const zip = await JSZip.loadAsync(real('xlookup.xlsx'));
    zip.file('xl/mystery.xml', '<mystery/>');
    const types = must(await zip.file('[Content_Types].xml')?.async('string'), 'types');
    zip.file(
      '[Content_Types].xml',
      types.replace(
        '</Types>',
        '<Override PartName="/xl/mystery.xml" ContentType="application/x-mystery+xml"/></Types>',
      ),
    );
    const { main, draft } = await withoutSheet3(zip);
    const [b, m, d] = await Promise.all(
      [main, main, draft].map((bytes) => xlsxEngine.parse(bytes)),
    );
    const out = await xlsxEngine.merge(b, m, d, {}).write({ base: main, main, branch: draft });
    expect(out.lost).toContain('1 part of type “application/x-mystery+xml”');
  });
});
