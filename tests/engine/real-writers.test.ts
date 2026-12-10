/**
 * The guard must not refuse well-formed files that real programs write. This
 * is the widest corpus that can be built here: workbooks and documents from
 * the writers installed with the app (ExcelJS buffered and streaming, the
 * docx library, fflate, archiver, JSZip) and packages built by hand to the
 * zip and XML shapes Excel and Word are documented to write. Every file must
 * be read, and so must everything each of the engine's writers makes from it.
 *
 * Files saved by Office itself are not in this corpus: no copy of Office runs
 * here (docs/limitations.md says so).
 *
 * fflate and archiver are installed as dependencies of the docx library and
 * of ExcelJS, not of the app, so each is loaded through the package that
 * depends on it, and typed here by the little of it these tests use.
 */
import { createRequire } from 'node:module';
import { PassThrough } from 'node:stream';
import * as docxLib from 'docx';
import ExcelJS from 'exceljs';
import JSZip from 'jszip';
import { describe, expect, it } from 'vitest';
import { must } from '../../src/engine/common/must';
import { docxEngine } from '../../src/engine/docx/engine';
import { parseDocx } from '../../src/engine/docx/parse';
import { redlineDocx } from '../../src/engine/docx/redline';
import { applyParagraphEdits } from '../../src/engine/docx/write';
import { readStamp, stampPackage } from '../../src/engine/stamp';
import { xlsxEngine } from '../../src/engine/xlsx/engine';
import { parseXlsx } from '../../src/engine/xlsx/parse';
import { applyEdits, recalcXlsx } from '../../src/engine/xlsx/write';
import { buildZip, type RawEntry } from './builders/zip';

/** `name`, as installed for `parent`, the package that depends on it. */
function dependencyOf(parent: string, name: string): unknown {
  try {
    return createRequire(createRequire(import.meta.url).resolve(parent))(name);
  } catch {
    throw new Error(
      `${name} is not installed with ${parent}, which these tests rely on to write files the way ${parent} does; it may have dropped it in an update`,
    );
  }
}

/** The part of fflate's interface used here. */
interface ZipEntry {
  push(chunk: Uint8Array, final: boolean): void;
}
interface Fflate {
  unzipSync(zip: Uint8Array): Record<string, Uint8Array>;
  zipSync(parts: Record<string, Uint8Array>, options: { level: number }): Uint8Array;
  Zip: new (sink: (error: Error | null, chunk: Uint8Array, final: boolean) => void) => {
    add(entry: ZipEntry): void;
    end(): void;
  };
  ZipDeflate: new (name: string, options: { level: number }) => ZipEntry;
}
const fflate = dependencyOf('docx', 'fflate') as Fflate;

/** The part of archiver's interface used here (it ships no types). */
interface Archiver {
  append(source: Buffer | NodeJS.ReadableStream, data: { name: string; store?: boolean }): void;
  pipe(stream: NodeJS.WritableStream): void;
  finalize(): Promise<void>;
}
const archiver = dependencyOf('exceljs', 'archiver') as (
  format: 'zip',
  options?: { zlib?: { level: number }; store?: boolean },
) => Archiver;

/** A 1×1 PNG. */
const PNG = Buffer.from(
  'iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mNkYPhfDwAChwGA60e6kgAAAABJRU5ErkJggg==',
  'base64',
);

const STAMP = {
  versionId: 3,
  fileId: 7,
  fileName: 'Größe.xlsx',
  label: 'Main version 3',
  sha256: 'cd',
  downloadedAt: '2026-12-10',
};

const SHEET = 'Übersicht €';

// --- workbooks from real writers ---------------------------------------------

/** What ExcelJS writes for a workbook using most of what it supports. */
async function excelJsBuffered(): Promise<Buffer> {
  const book = new ExcelJS.Workbook();
  book.creator = 'Größe';
  const sheet = book.addWorksheet(SHEET);
  sheet.columns = [
    { header: 'Name', key: 'name', width: 20 },
    { header: 'Betrag', key: 'amount', width: 12, style: { numFmt: '[>100]#,##0.00;0' } },
  ];
  sheet.addRow({ name: 'Miete', amount: 1200 });
  sheet.addRow({ name: 'Nebenkosten', amount: 80 });
  sheet.getCell('C2').value = { formula: 'B2*2', result: 2400 };
  sheet.getCell('C3').value = { formula: 'SUM(B2:B3)', result: 1280 };
  sheet.mergeCells('D1:E2');
  sheet.getCell('D1').value = 'zusammen';
  sheet.getCell('A5').value = {
    richText: [{ text: 'fett', font: { bold: true } }, { text: ' & <normal>' }],
  };
  sheet.getCell('A6').value = { text: 'Verweis', hyperlink: 'https://example.com/ä?x=1&y=2' };
  sheet.getCell('A7').note = 'Kommentar mit Ümlaut';
  sheet.getCell('A8').value = new Date(Date.UTC(2026, 11, 10));
  // ExcelJS writes data validations but its types do not declare them
  (
    sheet as unknown as { dataValidations: { add(ref: string, rule: object): void } }
  ).dataValidations.add('B2:B10', {
    type: 'whole',
    operator: 'between',
    formulae: [0, 100_000],
  });
  sheet.addConditionalFormatting({
    ref: 'B2:B10',
    rules: [
      {
        type: 'cellIs',
        operator: 'greaterThan',
        formulae: [1000],
        priority: 1,
        style: { fill: { type: 'pattern', pattern: 'solid', bgColor: { argb: 'FFFF0000' } } },
      },
    ],
  });
  sheet.views = [{ state: 'frozen', ySplit: 1 }];
  book.definedNames.add(`'${SHEET}'!$B$2`, 'Miete');
  sheet.addImage(book.addImage({ buffer: PNG, extension: 'png' } as never), 'F2:G4');
  sheet.addTable({
    name: 'Tabelle1',
    ref: 'A12',
    columns: [{ name: 'X' }, { name: 'Y' }],
    rows: [
      [1, 2],
      [3, 4],
    ],
  });
  const second = book.addWorksheet('Daten');
  second.getCell('A1').value = 'zweite';
  second.getColumn(3).width = 30;
  return Buffer.from(await book.xlsx.writeBuffer());
}

/** What ExcelJS's streaming writer (archiver underneath) writes. */
async function excelJsStreamed(): Promise<Buffer> {
  const out = new PassThrough();
  const chunks: Buffer[] = [];
  out.on('data', (chunk: Buffer) => chunks.push(chunk));
  const book = new ExcelJS.stream.xlsx.WorkbookWriter({
    stream: out,
    useStyles: true,
    useSharedStrings: true,
  });
  const sheet = book.addWorksheet(SHEET);
  sheet.columns = [{ width: 15 }, { width: 10 }];
  sheet.mergeCells('D1:E1');
  for (let r = 1; r <= 200; r++) sheet.addRow([`Zeile ${r} €`, r * 1.5]).commit();
  sheet.commit();
  await book.commit();
  return Buffer.concat(chunks);
}

/** A package's parts, by name. */
function partsOf(zip: Buffer): Record<string, Uint8Array> {
  return fflate.unzipSync(zip);
}

/** fflate's one-shot writer. */
const fflateSync = (zip: Buffer): Buffer => Buffer.from(fflate.zipSync(partsOf(zip), { level: 6 }));

/** fflate's streaming writer, which defers each entry's sizes to a data descriptor. */
function fflateStreamed(zip: Buffer): Promise<Buffer> {
  return new Promise((resolve, reject) => {
    const chunks: Uint8Array[] = [];
    const writer = new fflate.Zip((error, chunk, final) => {
      if (error) return reject(error);
      chunks.push(chunk);
      if (final) resolve(Buffer.concat(chunks));
    });
    for (const [name, content] of Object.entries(partsOf(zip))) {
      const entry = new fflate.ZipDeflate(name, { level: 6 });
      writer.add(entry);
      entry.push(content, true);
    }
    writer.end();
  });
}

/** archiver, every part given as a stream (so sizes go to a data descriptor) or as a buffer. */
async function archived(zip: Buffer, asStreams: boolean): Promise<Buffer> {
  const archive = archiver('zip', { zlib: { level: 9 } });
  const out = new PassThrough();
  const chunks: Buffer[] = [];
  out.on('data', (chunk: Buffer) => chunks.push(chunk));
  const done = new Promise((resolve) => out.on('end', resolve));
  archive.pipe(out);
  for (const [name, content] of Object.entries(partsOf(zip))) {
    const bytes = Buffer.from(content);
    if (asStreams) {
      const stream = new PassThrough();
      stream.end(bytes);
      archive.append(stream, { name });
    } else archive.append(bytes, { name, store: name.endsWith('.png') });
  }
  await archive.finalize();
  await done;
  return Buffer.concat(chunks);
}

/** JSZip writing with data descriptors, as it does when asked to stream. */
async function jszipStreamed(zip: Buffer): Promise<Buffer> {
  const loaded = await JSZip.loadAsync(zip);
  return loaded.generateAsync({ type: 'nodebuffer', compression: 'DEFLATE', streamFiles: true });
}

// --- documents from real writers ---------------------------------------------

/** What the docx library writes for a document using most of what it supports. */
async function docxLibrary(): Promise<Buffer> {
  const {
    CommentRangeEnd,
    CommentRangeStart,
    CommentReference,
    Document,
    ExternalHyperlink,
    Footer,
    FootnoteReferenceRun,
    Header,
    HeadingLevel,
    ImageRun,
    LevelFormat,
    Packer,
    Paragraph,
    Table,
    TableCell,
    TableRow,
    TextRun,
  } = docxLib;
  const document = new Document({
    creator: 'Größe',
    title: 'Mietvertrag',
    numbering: {
      config: [
        {
          reference: 'list',
          levels: [{ level: 0, format: LevelFormat.DECIMAL, text: '%1.' }],
        },
      ],
    },
    footnotes: { 1: { children: [new Paragraph('Fußnote')] } },
    comments: {
      children: [
        {
          id: 0,
          author: 'Prüfer',
          date: new Date(Date.UTC(2026, 11, 10)),
          children: [new Paragraph('Bitte prüfen')],
        },
      ],
    },
    sections: [
      {
        headers: { default: new Header({ children: [new Paragraph('Kopfzeile')] }) },
        footers: { default: new Footer({ children: [new Paragraph('Fußzeile')] }) },
        children: [
          new Paragraph({ text: 'Mietvertrag', heading: HeadingLevel.HEADING_1 }),
          new Paragraph({
            children: [
              new CommentRangeStart(0),
              new TextRun({ text: 'Die Miete', bold: true }),
              new TextRun(' beträgt 1.200 € & mehr <monatlich>.'),
              new CommentRangeEnd(0),
              new TextRun({ children: [new CommentReference(0)] }),
              new FootnoteReferenceRun(1),
            ],
          }),
          new Paragraph({ text: 'Erster Punkt', numbering: { reference: 'list', level: 0 } }),
          new Paragraph({ text: 'Zweiter Punkt', numbering: { reference: 'list', level: 0 } }),
          new Table({
            rows: [
              new TableRow({
                children: [
                  new TableCell({ children: [new Paragraph('Größe')] }),
                  new TableCell({ children: [new Paragraph('80 m²')] }),
                ],
              }),
            ],
          }),
          new Paragraph({
            children: [
              new ImageRun({ type: 'png', data: PNG, transformation: { width: 10, height: 10 } }),
            ],
          }),
          new Paragraph({
            children: [
              new ExternalHyperlink({
                children: [new TextRun('Verweis')],
                link: 'https://example.com/ä?x=1&y=2',
              }),
            ],
          }),
          new Paragraph('Letzter Absatz.'),
        ],
      },
    ],
  });
  return Packer.toBuffer(document);
}

// --- packages in the shapes Excel and Word write ------------------------------

/** Excel's declaration, with the line break it writes after it. */
const OFFICE_XML = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\r\n';
const MAIN = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main';
const REL = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const PKG_REL = 'http://schemas.openxmlformats.org/package/2006/relationships';
const MC = 'http://schemas.openxmlformats.org/markup-compatibility/2006';
const X14AC = 'http://schemas.microsoft.com/office/spreadsheetml/2009/9/ac';
const XR = 'http://schemas.microsoft.com/office/spreadsheetml/2014/revision';
const CT = 'application/vnd.openxmlformats-officedocument';

const part = (name: string, xml: string): RawEntry => ({ name, content: OFFICE_XML + xml });

/** A custom XML part as Office stores it for document properties and content controls. */
const CUSTOM_XML: RawEntry[] = [
  part(
    'customXml/item1.xml',
    '<b:Sources xmlns:b="http://schemas.openxmlformats.org/officeDocument/2006/bibliography" SelectedStyle="\\APASixthEditionOfficeOnline.xsl" StyleName="APA" Version="6"/>',
  ),
  part(
    'customXml/itemProps1.xml',
    '<ds:datastoreItem ds:itemID="{A1B2C3D4-0000-0000-0000-000000000001}" xmlns:ds="http://schemas.openxmlformats.org/officeDocument/2006/customXml"><ds:schemaRefs><ds:schemaRef ds:uri="http://schemas.openxmlformats.org/officeDocument/2006/bibliography"/></ds:schemaRefs></ds:datastoreItem>',
  ),
  part(
    'customXml/_rels/item1.xml.rels',
    `<Relationships xmlns="${PKG_REL}"><Relationship Id="rId1" Type="${REL}/customXmlProps" Target="itemProps1.xml"/></Relationships>`,
  ),
];

/**
 * A workbook in the shape Excel writes: its namespaces and revision ids, the
 * alternate content in the workbook, every column formatted (select-all),
 * shared formulas, a calculation chain, printer settings and custom XML.
 */
function excelShaped(): Buffer {
  const sheet = `<worksheet xmlns="${MAIN}" xmlns:r="${REL}" xmlns:mc="${MC}" mc:Ignorable="x14ac xr xr2 xr3" xmlns:x14ac="${X14AC}" xmlns:xr="${XR}" xr:uid="{00000000-0001-0000-0000-000000000000}"><sheetPr><pageSetUpPr fitToPage="1"/></sheetPr><dimension ref="A1:C4"/><sheetViews><sheetView tabSelected="1" workbookViewId="0"><selection activeCell="A1" sqref="A1"/></sheetView></sheetViews><sheetFormatPr defaultRowHeight="15" x14ac:dyDescent="0.25"/><cols><col min="1" max="16384" width="11.42578125" style="1"/></cols><sheetData><row r="1" spans="1:3" x14ac:dyDescent="0.25"><c r="A1" t="s"><v>0</v></c><c r="B1" s="1"><v>1200</v></c><c r="C1"><f>B1*2</f><v>2400</v></c></row><row r="2" spans="1:3" x14ac:dyDescent="0.25"><c r="A2" t="s"><v>1</v></c><c r="B2" s="1"><v>80</v></c><c r="C2"><f t="shared" ref="C2:C4" si="0">B2*2</f><v>160</v></c></row><row r="3" spans="1:3" x14ac:dyDescent="0.25"><c r="B3"><v>5</v></c><c r="C3"><f t="shared" si="0"/><v>10</v></c></row><row r="4" spans="1:3" x14ac:dyDescent="0.25"><c r="B4"><v>6</v></c><c r="C4"><f t="shared" si="0"/><v>12</v></c></row></sheetData><pageMargins left="0.7" right="0.7" top="0.78740157499999996" bottom="0.78740157499999996" header="0.3" footer="0.3"/><pageSetup paperSize="9" orientation="portrait" r:id="rId1"/><extLst><ext uri="{CCE6A557-97BC-4b89-ADB6-D9C93CAAB3DF}" xmlns:x14="http://schemas.microsoft.com/office/spreadsheetml/2009/9/main"><x14:dataValidations count="0" xmlns:xm="http://schemas.microsoft.com/office/excel/2006/main"/></ext></extLst></worksheet>`;
  const workbook = `<workbook xmlns="${MAIN}" xmlns:r="${REL}" xmlns:mc="${MC}" mc:Ignorable="x15 xr xr6 xr10 xr2" xmlns:x15="http://schemas.microsoft.com/office/spreadsheetml/2010/11/main" xmlns:xr="${XR}"><fileVersion appName="xl" lastEdited="7" lowestEdited="7" rupBuild="27425"/><workbookPr defaultThemeVersion="166925"/><mc:AlternateContent xmlns:mc="${MC}"><mc:Choice Requires="x15"><x15ac:absPath url="C:\\Users\\Prüfer\\Documents\\" xmlns:x15ac="http://schemas.microsoft.com/office/spreadsheetml/2010/11/ac"/></mc:Choice></mc:AlternateContent><xr:revisionPtr revIDLastSave="0" documentId="8_{00000000-0000-0000-0000-000000000000}" xr6:coauthVersionLast="47" xr6:coauthVersionMax="47" xr10:uidLastSave="{00000000-0000-0000-0000-000000000000}" xmlns:xr6="http://schemas.microsoft.com/office/spreadsheetml/2016/revision6" xmlns:xr10="http://schemas.microsoft.com/office/spreadsheetml/2016/revision10"/><bookViews><workbookView xWindow="-120" yWindow="-120" windowWidth="29040" windowHeight="15840"/></bookViews><sheets><sheet name="${SHEET}" sheetId="1" r:id="rId1"/></sheets><definedNames><definedName name="_xlnm.Print_Area" localSheetId="0">'${SHEET}'!$A$1:$C$4</definedName></definedNames><calcPr calcId="191029"/></workbook>`;
  const styles = `<styleSheet xmlns="${MAIN}" xmlns:mc="${MC}" mc:Ignorable="x14ac x16r2 xr" xmlns:x14ac="${X14AC}"><numFmts count="1"><numFmt numFmtId="164" formatCode="[>100]#,##0.00\\ &quot;€&quot;;0"/></numFmts><fonts count="1" x14ac:knownFonts="1"><font><sz val="11"/><color theme="1"/><name val="Calibri"/><family val="2"/><scheme val="minor"/></font></fonts><fills count="2"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill></fills><borders count="1"><border><left/><right/><top/><bottom/><diagonal/></border></borders><cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs><cellXfs count="2"><xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/><xf numFmtId="164" fontId="0" fillId="0" borderId="0" xfId="0" applyNumberFormat="1"/></cellXfs><cellStyles count="1"><cellStyle name="Standard" xfId="0" builtinId="0"/></cellStyles><dxfs count="0"/><tableStyles count="0" defaultTableStyle="TableStyleMedium2" defaultPivotStyle="PivotStyleLight16"/></styleSheet>`;
  return buildZip([
    part(
      '[Content_Types].xml',
      `<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="bin" ContentType="${CT}.spreadsheetml.printerSettings"/><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/xl/workbook.xml" ContentType="${CT}.spreadsheetml.sheet.main+xml"/><Override PartName="/xl/worksheets/sheet1.xml" ContentType="${CT}.spreadsheetml.worksheet+xml"/><Override PartName="/xl/styles.xml" ContentType="${CT}.spreadsheetml.styles+xml"/><Override PartName="/xl/sharedStrings.xml" ContentType="${CT}.spreadsheetml.sharedStrings+xml"/><Override PartName="/xl/calcChain.xml" ContentType="${CT}.spreadsheetml.calcChain+xml"/><Override PartName="/customXml/itemProps1.xml" ContentType="${CT}.customXmlProperties+xml"/><Override PartName="/docProps/core.xml" ContentType="application/vnd.openxmlformats-package.core-properties+xml"/><Override PartName="/docProps/app.xml" ContentType="${CT}.extended-properties+xml"/></Types>`,
    ),
    part(
      '_rels/.rels',
      `<Relationships xmlns="${PKG_REL}"><Relationship Id="rId3" Type="${REL}/extended-properties" Target="docProps/app.xml"/><Relationship Id="rId2" Type="http://schemas.openxmlformats.org/package/2006/relationships/metadata/core-properties" Target="docProps/core.xml"/><Relationship Id="rId1" Type="${REL}/officeDocument" Target="xl/workbook.xml"/></Relationships>`,
    ),
    part(
      'docProps/app.xml',
      '<Properties xmlns="http://schemas.openxmlformats.org/officeDocument/2006/extended-properties" xmlns:vt="http://schemas.openxmlformats.org/officeDocument/2006/docPropsVTypes"><Application>Microsoft Excel</Application><DocSecurity>0</DocSecurity><ScaleCrop>false</ScaleCrop><HeadingPairs><vt:vector size="2" baseType="variant"><vt:variant><vt:lpstr>Arbeitsblätter</vt:lpstr></vt:variant><vt:variant><vt:i4>1</vt:i4></vt:variant></vt:vector></HeadingPairs><TitlesOfParts><vt:vector size="1" baseType="lpstr"><vt:lpstr>Übersicht €</vt:lpstr></vt:vector></TitlesOfParts><AppVersion>16.0300</AppVersion></Properties>',
    ),
    part(
      'docProps/core.xml',
      '<cp:coreProperties xmlns:cp="http://schemas.openxmlformats.org/package/2006/metadata/core-properties" xmlns:dc="http://purl.org/dc/elements/1.1/" xmlns:dcterms="http://purl.org/dc/terms/" xmlns:dcmitype="http://purl.org/dc/dcmitype/" xmlns:xsi="http://www.w3.org/2001/XMLSchema-instance"><dc:creator>Prüfer</dc:creator><cp:lastModifiedBy>Prüfer</cp:lastModifiedBy><dcterms:created xsi:type="dcterms:W3CDTF">2026-12-01T09:00:00Z</dcterms:created><dcterms:modified xsi:type="dcterms:W3CDTF">2026-12-10T09:00:00Z</dcterms:modified></cp:coreProperties>',
    ),
    part('xl/workbook.xml', workbook),
    part(
      'xl/_rels/workbook.xml.rels',
      `<Relationships xmlns="${PKG_REL}"><Relationship Id="rId3" Type="${REL}/styles" Target="styles.xml"/><Relationship Id="rId4" Type="${REL}/sharedStrings" Target="sharedStrings.xml"/><Relationship Id="rId5" Type="${REL}/calcChain" Target="calcChain.xml"/><Relationship Id="rId1" Type="${REL}/worksheet" Target="worksheets/sheet1.xml"/><Relationship Id="rId6" Type="${REL}/customXml" Target="../customXml/item1.xml"/></Relationships>`,
    ),
    part('xl/worksheets/sheet1.xml', sheet),
    part(
      'xl/worksheets/_rels/sheet1.xml.rels',
      `<Relationships xmlns="${PKG_REL}"><Relationship Id="rId1" Type="${REL}/printerSettings" Target="../printerSettings/printerSettings1.bin"/></Relationships>`,
    ),
    { name: 'xl/printerSettings/printerSettings1.bin', content: Buffer.alloc(64, 7) },
    part('xl/styles.xml', styles),
    part(
      'xl/sharedStrings.xml',
      `<sst xmlns="${MAIN}" count="2" uniqueCount="2"><si><t>Miete</t></si><si><r><rPr><b/><sz val="11"/></rPr><t xml:space="preserve">Neben </t></r><r><t>kosten</t></r></si></sst>`,
    ),
    part(
      'xl/calcChain.xml',
      `<calcChain xmlns="${MAIN}"><c r="C1" i="1"/><c r="C2"/><c r="C3"/><c r="C4"/></calcChain>`,
    ),
    ...CUSTOM_XML,
  ]);
}

const W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
const W14 = 'http://schemas.microsoft.com/office/word/2010/wordml';

/** A paragraph as Word writes one: paragraph and text ids, revision ids, spacing. */
const wordParagraph = (id: string, inner: string): string =>
  `<w:p w14:paraId="${id}" w14:textId="77777777" w:rsidR="00A1B2C3" w:rsidRDefault="00A1B2C3"><w:pPr><w:spacing w:after="160"/></w:pPr>${inner}</w:p>`;

/**
 * A document in the shape Word writes: its namespaces, revision ids and
 * paragraph ids, proofing marks, bookmarks, a content control, a field,
 * rendered page breaks, an image, settings and custom XML.
 */
function wordShaped(): Buffer {
  const body = [
    wordParagraph(
      '1A2B3C4D',
      '<w:bookmarkStart w:id="0" w:name="_Toc1"/><w:r><w:rPr><w:b/></w:rPr><w:t>Mietvertrag</w:t></w:r><w:bookmarkEnd w:id="0"/>',
    ),
    wordParagraph(
      '2B3C4D5E',
      '<w:r><w:t xml:space="preserve">Die Miete beträgt </w:t></w:r><w:proofErr w:type="spellStart"/><w:r><w:t>1.200 €</w:t></w:r><w:proofErr w:type="spellEnd"/><w:r><w:lastRenderedPageBreak/><w:t xml:space="preserve"> &amp; mehr.</w:t></w:r>',
    ),
    `<w:sdt><w:sdtPr><w:alias w:val="Datum"/><w:id w:val="-1234"/><w:date><w:dateFormat w:val="dd.MM.yyyy"/></w:date></w:sdtPr><w:sdtContent>${wordParagraph('3C4D5E6F', '<w:r><w:t>10.12.2026</w:t></w:r>')}</w:sdtContent></w:sdt>`,
    wordParagraph(
      '4D5E6F70',
      '<w:fldSimple w:instr=" PAGE   \\* MERGEFORMAT "><w:r><w:t>1</w:t></w:r></w:fldSimple><w:r><w:drawing><wp:inline distT="0" distB="0" distL="0" distR="0"><wp:extent cx="9525" cy="9525"/><wp:docPr id="1" name="Grafik 1"/><a:graphic xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture"><pic:pic xmlns:pic="http://schemas.openxmlformats.org/drawingml/2006/picture"><pic:nvPicPr><pic:cNvPr id="1" name="Größe.png"/><pic:cNvPicPr/></pic:nvPicPr><pic:blipFill><a:blip r:embed="rId4"/><a:stretch><a:fillRect/></a:stretch></pic:blipFill><pic:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="9525" cy="9525"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></pic:spPr></pic:pic></a:graphicData></a:graphic></wp:inline></w:drawing></w:r>',
    ),
    `<w:tbl><w:tblPr><w:tblW w:w="0" w:type="auto"/></w:tblPr><w:tblGrid><w:gridCol w:w="4531"/></w:tblGrid><w:tr w:rsidR="00A1B2C3"><w:tc><w:tcPr><w:tcW w:w="4531" w:type="dxa"/></w:tcPr>${wordParagraph('5E6F7081', '<w:r><w:t>Größe</w:t></w:r>')}</w:tc></w:tr></w:tbl>`,
    wordParagraph('6F708192', '<w:r><w:t>Letzter Absatz.</w:t></w:r>'),
    '<w:sectPr w:rsidR="00A1B2C3"><w:pgSz w:w="11906" w:h="16838"/><w:pgMar w:top="1417" w:right="1417" w:bottom="1134" w:left="1417" w:header="708" w:footer="708" w:gutter="0"/><w:cols w:space="708"/><w:docGrid w:linePitch="360"/></w:sectPr>',
  ].join('');
  const document = `<w:document xmlns:wpc="http://schemas.microsoft.com/office/word/2010/wordprocessingCanvas" xmlns:mc="${MC}" xmlns:r="${REL}" xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing" xmlns:w="${W}" xmlns:w14="${W14}" mc:Ignorable="w14 w15 wp14"><w:body>${body}</w:body></w:document>`;
  return buildZip([
    part(
      '[Content_Types].xml',
      `<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="png" ContentType="image/png"/><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/word/document.xml" ContentType="${CT}.wordprocessingml.document.main+xml"/><Override PartName="/word/styles.xml" ContentType="${CT}.wordprocessingml.styles+xml"/><Override PartName="/word/settings.xml" ContentType="${CT}.wordprocessingml.settings+xml"/><Override PartName="/customXml/itemProps1.xml" ContentType="${CT}.customXmlProperties+xml"/><Override PartName="/docProps/custom.xml" ContentType="${CT}.custom-properties+xml"/></Types>`,
    ),
    part(
      '_rels/.rels',
      `<Relationships xmlns="${PKG_REL}"><Relationship Id="rId4" Type="${REL}/custom-properties" Target="docProps/custom.xml"/><Relationship Id="rId1" Type="${REL}/officeDocument" Target="word/document.xml"/></Relationships>`,
    ),
    part(
      'docProps/custom.xml',
      '<Properties xmlns="http://schemas.openxmlformats.org/officeDocument/2006/custom-properties" xmlns:vt="http://schemas.openxmlformats.org/officeDocument/2006/docPropsVTypes"><property fmtid="{D5CDD505-2E9C-101B-9397-08002B2CF9AE}" pid="2" name="Abteilung"><vt:lpwstr>Recht &amp; Verträge</vt:lpwstr></property></Properties>',
    ),
    part('word/document.xml', document),
    part(
      'word/_rels/document.xml.rels',
      `<Relationships xmlns="${PKG_REL}"><Relationship Id="rId3" Type="${REL}/settings" Target="settings.xml"/><Relationship Id="rId2" Type="${REL}/styles" Target="styles.xml"/><Relationship Id="rId4" Type="${REL}/image" Target="media/Größe.png"/><Relationship Id="rId1" Type="${REL}/customXml" Target="../customXml/item1.xml"/></Relationships>`,
    ),
    part(
      'word/styles.xml',
      `<w:styles xmlns:w="${W}"><w:docDefaults><w:rPrDefault><w:rPr><w:lang w:val="de-DE"/></w:rPr></w:rPrDefault></w:docDefaults><w:style w:type="paragraph" w:default="1" w:styleId="Standard"><w:name w:val="Normal"/></w:style></w:styles>`,
    ),
    part(
      'word/settings.xml',
      `<w:settings xmlns:w="${W}"><w:zoom w:percent="100"/><w:defaultTabStop w:val="708"/><w:rsids><w:rsidRoot w:val="00A1B2C3"/><w:rsid w:val="00A1B2C3"/></w:rsids></w:settings>`,
    ),
    { name: 'word/media/Größe.png', content: PNG, flags: 0x0800, stored: true },
    ...CUSTOM_XML,
  ]);
}

// --- what every writer makes from a file ---------------------------------------

/** The name of the first sheet ExcelJS reads in a workbook. */
async function firstSheet(file: Buffer): Promise<string> {
  return must((await parseXlsx(file)).sheets[0], 'a sheet').name;
}

/** Every workbook writer's output from `file`, each named. */
async function workbookOutputs(file: Buffer): Promise<Array<[string, Buffer]>> {
  const sheet = await firstSheet(file);
  const edited = await applyEdits(file, [{ kind: 'set', sheet, addr: 'B2', input: '99' }]);
  const inserted = await applyEdits(file, [{ kind: 'insertRow', sheet, row: 1 }]);
  const [base, main, branch] = await Promise.all(
    [file, file, edited].map((buffer) => xlsxEngine.parse(buffer)),
  );
  const merged = await xlsxEngine
    .merge(base, main, branch, {})
    .write({ base: file, main: file, branch: edited });
  return [
    ['applyEdits', edited],
    ['applyEdits, a row inserted', inserted],
    ['recalcXlsx', await recalcXlsx(file)],
    ['stampPackage', await stampPackage(file, STAMP)],
    ['a merge', merged.buffer],
  ];
}

/** Every document writer's output from `file`, each named. */
async function documentOutputs(file: Buffer): Promise<Array<[string, Buffer]>> {
  const model = await parseDocx(file);
  const index = model.blocks.findIndex((block) => block.kind === 'p' && block.text);
  const draft = await applyParagraphEdits(file, [{ index, text: 'Geänderte Größe & <mehr>' }]);
  const [base, main, branch] = await Promise.all(
    [file, file, draft].map((buffer) => docxEngine.parse(buffer)),
  );
  const merged = await docxEngine
    .merge(base, main, branch, {})
    .write({ base: file, main: file, branch: draft });
  return [
    ['applyParagraphEdits', draft],
    ['redlineDocx', await redlineDocx(file, draft, 'Prüfer', new Date('2026-12-10'))],
    ['stampPackage', await stampPackage(file, STAMP)],
    ['a merge', merged.buffer],
  ];
}

describe('workbooks written by real programs are read, and so is all the engine writes from them', () => {
  const writers: Array<[string, () => Promise<Buffer>]> = [
    ['ExcelJS', excelJsBuffered],
    ['ExcelJS streaming (archiver)', excelJsStreamed],
    ['fflate', async () => fflateSync(await excelJsBuffered())],
    ['fflate streaming', async () => fflateStreamed(await excelJsBuffered())],
    ['archiver', async () => archived(await excelJsBuffered(), false)],
    ['archiver from streams', async () => archived(await excelJsBuffered(), true)],
    ['JSZip streaming', async () => jszipStreamed(await excelJsBuffered())],
    ['the shape Excel writes', async () => excelShaped()],
    ['the shape Excel writes, through fflate streaming', async () => fflateStreamed(excelShaped())],
  ];

  it.each(writers)('%s', async (_writer, write) => {
    const file = await write();
    const model = await parseXlsx(file);
    expect(model.sheets.length).toBeGreaterThan(0);
    expect(xlsxEngine.diff(model, model)).toBeTruthy();
    for (const [writer, output] of await workbookOutputs(file)) {
      await expect(parseXlsx(output), writer).resolves.toBeTruthy();
      expect((await readStamp(await stampPackage(output, STAMP)))?.stamp.versionId, writer).toBe(3);
    }
  });
});

describe('documents written by real programs are read, and so is all the engine writes from them', () => {
  const writers: Array<[string, () => Promise<Buffer>]> = [
    ['the docx library', docxLibrary],
    ['fflate', async () => fflateSync(await docxLibrary())],
    ['fflate streaming', async () => fflateStreamed(await docxLibrary())],
    ['archiver from streams', async () => archived(await docxLibrary(), true)],
    ['JSZip streaming', async () => jszipStreamed(await docxLibrary())],
    ['the shape Word writes', async () => wordShaped()],
    ['the shape Word writes, through archiver', async () => archived(wordShaped(), false)],
  ];

  it.each(writers)('%s', async (_writer, write) => {
    const file = await write();
    const model = await parseDocx(file);
    expect(model.blocks.length).toBeGreaterThan(3);
    expect(docxEngine.diff(model, model)).toBeTruthy();
    for (const [writer, output] of await documentOutputs(file)) {
      await expect(parseDocx(output), writer).resolves.toBeTruthy();
      expect((await readStamp(await stampPackage(output, STAMP)))?.stamp.versionId, writer).toBe(3);
    }
  });
});
