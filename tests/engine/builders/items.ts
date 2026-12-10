/**
 * Workbooks holding what lies beside the cells, written part by part as
 * Excel writes them: defined names, hidden sheets, notes (a comments part and
 * its VML), data validation and conditional formats with their formats.
 */
import { buildZip, type RawEntry } from './zip';

const XML = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>';
const MAIN = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main';
const R = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const PR = 'http://schemas.openxmlformats.org/package/2006/relationships';
const CT = 'application/vnd.openxmlformats-officedocument.spreadsheetml';

export interface ItemSheet {
  name: string;
  state?: 'hidden' | 'veryHidden';
  /** values by row from A1; numbers or text */
  rows?: Array<Array<number | string>>;
  /** what follows the cells in the sheet part: conditional formats, validation... */
  tail?: string;
  /** notes by cell, e.g. { C1: 'Check this' } */
  notes?: Record<string, string>;
}

export interface ItemBook {
  sheets: ItemSheet[];
  names?: Array<{ name: string; formula: string; scope?: number; hidden?: boolean }>;
  /** the <dxf> formats conditional formats refer to by index */
  dxfs?: string[];
}

const escape = (text: string): string =>
  text.replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/"/g, '&quot;');

const column = (c: number): string =>
  c <= 26
    ? String.fromCharCode(64 + c)
    : column(Math.floor((c - 1) / 26)) + column(((c - 1) % 26) + 1);

function sheetXml(sheet: ItemSheet, hasNotes: boolean): string {
  const rows = (sheet.rows ?? [])
    .map(
      (row, i) =>
        `<row r="${i + 1}">${row
          .map((value, j) => {
            const ref = `${column(j + 1)}${i + 1}`;
            return typeof value === 'number'
              ? `<c r="${ref}"><v>${value}</v></c>`
              : `<c r="${ref}" t="inlineStr"><is><t>${escape(value)}</t></is></c>`;
          })
          .join('')}</row>`,
    )
    .join('');
  const legacy = hasNotes ? '<legacyDrawing r:id="rIdVml"/>' : '';
  return `${XML}<worksheet xmlns="${MAIN}" xmlns:r="${R}"><sheetData>${rows}</sheetData>${sheet.tail ?? ''}${legacy}</worksheet>`;
}

function commentsXml(notes: Record<string, string>): string {
  const list = Object.entries(notes)
    .map(
      ([ref, text]) =>
        `<comment ref="${ref}" authorId="0"><text><r><t>${escape(text)}</t></r></text></comment>`,
    )
    .join('');
  return `${XML}<comments xmlns="${MAIN}"><authors><author>Tester</author></authors><commentList>${list}</commentList></comments>`;
}

function vmlXml(notes: Record<string, string>): string {
  const shapes = Object.keys(notes)
    .map((ref, i) => {
      const [, letters, digits] = /^([A-Z]+)(\d+)$/.exec(ref) ?? [];
      const c = [...letters].reduce((n, ch) => n * 26 + ch.charCodeAt(0) - 64, 0);
      return `<v:shape id="_x0000_s${1025 + i}" type="#_x0000_t202" style="position:absolute;visibility:hidden" fillcolor="#ffffe1"><x:ClientData ObjectType="Note"><x:MoveWithCells/><x:SizeWithCells/><x:Anchor>${c}, 15, ${Number(digits) - 1}, 2, ${c + 2}, 15, ${Number(digits) + 3}, 16</x:Anchor><x:AutoFill>False</x:AutoFill><x:Row>${Number(digits) - 1}</x:Row><x:Column>${c - 1}</x:Column></x:ClientData></v:shape>`;
    })
    .join('');
  return `<xml xmlns:v="urn:schemas-microsoft-com:vml" xmlns:o="urn:schemas-microsoft-com:office:office" xmlns:x="urn:schemas-microsoft-com:office:excel"><v:shapetype id="_x0000_t202" coordsize="21600,21600" o:spt="202" path="m,l,21600r21600,l21600,xe"><v:stroke joinstyle="miter"/><v:path gradientshapeok="t" o:connecttype="rect"/></v:shapetype>${shapes}</xml>`;
}

/** The parts of a workbook holding `book`. */
export function itemParts(book: ItemBook): RawEntry[] {
  const overrides: Array<[string, string]> = [
    ['xl/workbook.xml', `${CT}.sheet.main+xml`],
    ['xl/styles.xml', `${CT}.styles+xml`],
  ];
  const entries: RawEntry[] = [];
  book.sheets.forEach((sheet, i) => {
    const part = `xl/worksheets/sheet${i + 1}.xml`;
    overrides.push([part, `${CT}.worksheet+xml`]);
    const notes = sheet.notes && Object.keys(sheet.notes).length ? sheet.notes : undefined;
    entries.push({ name: part, content: sheetXml(sheet, !!notes) });
    if (!notes) return;
    const comments = `xl/comments${i + 1}.xml`;
    overrides.push([comments, `${CT}.comments+xml`]);
    entries.push({ name: comments, content: commentsXml(notes) });
    entries.push({ name: `xl/drawings/vmlDrawing${i + 1}.vml`, content: vmlXml(notes) });
    entries.push({
      name: `xl/worksheets/_rels/sheet${i + 1}.xml.rels`,
      content: `${XML}<Relationships xmlns="${PR}"><Relationship Id="rIdVml" Type="${R}/vmlDrawing" Target="../drawings/vmlDrawing${i + 1}.vml"/><Relationship Id="rIdComments" Type="${R}/comments" Target="../comments${i + 1}.xml"/></Relationships>`,
    });
  });
  const names = (book.names ?? [])
    .map(
      (name) =>
        `<definedName name="${escape(name.name)}"${name.scope === undefined ? '' : ` localSheetId="${name.scope}"`}${name.hidden ? ' hidden="1"' : ''}>${escape(name.formula)}</definedName>`,
    )
    .join('');
  const sheets = book.sheets
    .map(
      (sheet, i) =>
        `<sheet name="${escape(sheet.name)}" sheetId="${i + 1}"${sheet.state ? ` state="${sheet.state}"` : ''} r:id="rId${i + 1}"/>`,
    )
    .join('');
  const dxfs = book.dxfs ?? [];
  return [
    {
      name: '[Content_Types].xml',
      content: `${XML}<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Default Extension="vml" ContentType="application/vnd.openxmlformats-officedocument.vmlDrawing"/>${overrides
        .map(([part, type]) => `<Override PartName="/${part}" ContentType="${type}"/>`)
        .join('')}</Types>`,
    },
    {
      name: '_rels/.rels',
      content: `${XML}<Relationships xmlns="${PR}"><Relationship Id="rId1" Type="${R}/officeDocument" Target="xl/workbook.xml"/></Relationships>`,
    },
    {
      name: 'xl/workbook.xml',
      content: `${XML}<workbook xmlns="${MAIN}" xmlns:r="${R}"><bookViews><workbookView activeTab="0"/></bookViews><sheets>${sheets}</sheets>${names ? `<definedNames>${names}</definedNames>` : ''}<calcPr calcId="191029"/></workbook>`,
    },
    {
      name: 'xl/_rels/workbook.xml.rels',
      content: `${XML}<Relationships xmlns="${PR}">${book.sheets
        .map(
          (_, i) =>
            `<Relationship Id="rId${i + 1}" Type="${R}/worksheet" Target="worksheets/sheet${i + 1}.xml"/>`,
        )
        .join(
          '',
        )}<Relationship Id="rIdStyles" Type="${R}/styles" Target="styles.xml"/></Relationships>`,
    },
    {
      name: 'xl/styles.xml',
      content: `${XML}<styleSheet xmlns="${MAIN}"><fonts count="1"><font><sz val="11"/><name val="Calibri"/></font></fonts><fills count="2"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill></fills><borders count="1"><border><left/><right/><top/><bottom/><diagonal/></border></borders><cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs><cellXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/></cellXfs><dxfs count="${dxfs.length}">${dxfs.join('')}</dxfs></styleSheet>`,
    },
    ...entries,
  ];
}

/** A workbook file holding `book`. */
export const itemWorkbook = (book: ItemBook): Buffer => buildZip(itemParts(book));

/** A conditional format over `ref`: cells greater than `value`, in format `dxfId`. */
export const greaterThan = (ref: string, value: number, dxfId: number, priority = 1): string =>
  `<conditionalFormatting sqref="${ref}"><cfRule type="cellIs" dxfId="${dxfId}" priority="${priority}" operator="greaterThan"><formula>${value}</formula></cfRule></conditionalFormatting>`;

/** Validation over `ref`: whole numbers between `low` and `high`. */
export const wholeBetween = (ref: string, low: number, high: number): string =>
  `<dataValidation type="whole" allowBlank="1" showErrorMessage="1" sqref="${ref}"><formula1>${low}</formula1><formula2>${high}</formula2></dataValidation>`;

/** Validation elements in their list. */
export const validations = (...items: string[]): string =>
  items.length
    ? `<dataValidations count="${items.length}">${items.join('')}</dataValidations>`
    : '';

/** A fill format for conditional formats. */
export const fill = (rgb: string): string =>
  `<dxf><fill><patternFill><bgColor rgb="FF${rgb}"/></patternFill></fill></dxf>`;
