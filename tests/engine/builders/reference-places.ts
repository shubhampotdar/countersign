/**
 * A workbook holding a reference in every place of REFERENCE_PLACES
 * (shift-refs.ts), each pointing at cells of sheet S1, for guard H of the
 * sixth review. The positions go through a `Layout`, so the same builder
 * writes the file before an edit and the file as it must read after it: a
 * row inserted or deleted, a column inserted or deleted, the sheet renamed.
 *
 * S1 holds 7 rows and 7 columns: a header row (H1 to H7), then numbers. The
 * places, in the base layout: a merged range, rules, validation and the
 * like over B4:C5; a sheet filter over B1:C6; a table over E1:F5; a pivot
 * table placed at G5:G7 reading B1:C6; a chart over B2:C6 drawn from B4 to
 * D6; a note and a threaded comment on B4; form controls linked to B4.
 */
import { buildZip, type RawEntry } from './zip';

const XML = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>';
const MAIN = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main';
const R = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const PR = 'http://schemas.openxmlformats.org/package/2006/relationships';
const CT = 'application/vnd.openxmlformats-officedocument';
const X14 = 'http://schemas.microsoft.com/office/spreadsheetml/2009/9/main';
const XM = 'http://schemas.microsoft.com/office/excel/2006/main';
const XDR = 'http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing';
const A = 'http://schemas.openxmlformats.org/drawingml/2006/main';
const C = 'http://schemas.openxmlformats.org/drawingml/2006/chart';
const PERSON = '{11111111-1111-1111-1111-111111111111}';

export const ROWS = 7;
export const COLS = 7;

/** Where the base layout's rows and columns are after an edit. */
export interface Layout {
  /** S1's name */
  sheet: string;
  /** a base row's row now (1-based), or null when it was deleted */
  row: (r: number) => number | null;
  col: (c: number) => number | null;
  /** the columns now, each a base column or 'new' */
  columns: Array<number | 'new'>;
  rows: Array<number | 'new'>;
}

export const BASE: Layout = layout('S1', [], [], [], []);

/** An axis's positions after inserts before, and deletes at, base positions. */
function axis(size: number, inserts: number[], deletes: number[]): Array<number | 'new'> {
  const out: Array<number | 'new'> = [];
  for (let i = 1; i <= size; i++) {
    for (const at of inserts) if (at === i) out.push('new');
    if (!deletes.includes(i)) out.push(i);
  }
  return out;
}

/** Where a base position is now (1-based), or null when it was deleted. */
function find(list: Array<number | 'new'>, i: number): number | null {
  const at = list.indexOf(i);
  return at < 0 ? null : at + 1;
}

/** The layout after rows and columns are inserted before, or deleted at, base positions. */
export function layout(
  sheet: string,
  insertRows: number[],
  deleteRows: number[],
  insertCols: number[],
  deleteCols: number[],
): Layout {
  const rows = axis(ROWS, insertRows, deleteRows);
  const columns = axis(COLS, insertCols, deleteCols);
  return { sheet, rows, columns, row: (r) => find(rows, r), col: (c) => find(columns, c) };
}

const letters = (c: number): string =>
  c <= 26
    ? String.fromCharCode(64 + c)
    : letters(Math.floor((c - 1) / 26)) + letters(((c - 1) % 26) + 1);

/** The parts that hold references, by group; a book may hold some of them. */
export type Group = 'sheet' | 'names' | 'table' | 'pivot' | 'chart' | 'notes' | 'controls';
export const GROUPS: Group[] = ['sheet', 'names', 'table', 'pivot', 'chart', 'notes', 'controls'];

/** The parts each group's places are in, and the places (REFERENCE_PLACES keys) it plants. */
export const PLANTED: Record<Group, { parts: string[]; places: string[] }> = {
  sheet: {
    parts: ['xl/worksheets/sheet1.xml'],
    places: [
      'worksheet dimension ref',
      'worksheet mergeCell ref',
      'worksheet conditionalFormatting sqref',
      'worksheet formula #',
      'worksheet formula1 #',
      'worksheet formula2 #',
      'worksheet dataValidation sqref',
      'worksheet hyperlink ref',
      'worksheet hyperlink location',
      'worksheet cfvo val',
      'worksheet autoFilter ref',
      'worksheet sortState ref',
      'worksheet sortCondition ref',
      'worksheet protectedRange sqref',
      'worksheet ignoredError sqref',
      'worksheet cellWatch r',
      'worksheet scenarios sqref',
      'worksheet inputCells r',
      'worksheet dataRef ref',
      'worksheet f #',
      'worksheet sqref #',
      'worksheet brk id',
    ],
  },
  names: { parts: ['xl/workbook.xml'], places: ['workbook definedName #'] },
  table: {
    parts: ['xl/tables/table1.xml'],
    places: [
      'table table ref',
      'table autoFilter ref',
      'table sortState ref',
      'table sortCondition ref',
      'table calculatedColumnFormula #',
      'table totalsRowFormula #',
    ],
  },
  pivot: {
    parts: ['xl/pivotTables/pivotTable1.xml', 'xl/pivotCache/pivotCacheDefinition1.xml'],
    places: ['pivotTable location ref', 'pivotCache worksheetSource ref'],
  },
  chart: {
    parts: ['xl/charts/chart1.xml', 'xl/drawings/drawing1.xml'],
    places: ['chart f #', 'drawing row #', 'drawing col #'],
  },
  notes: {
    parts: [
      'xl/comments1.xml',
      'xl/threadedComments/threadedComment1.xml',
      'xl/drawings/vmlDrawing1.vml',
    ],
    places: [
      'comments comment ref',
      'threadedComments threadedComment ref',
      'vml Row #',
      'vml Column #',
      'vml Anchor #',
    ],
  },
  controls: {
    parts: [
      'xl/ctrlProps/ctrlProp1.xml',
      'xl/drawings/vmlDrawing1.vml',
      'xl/worksheets/sheet1.xml',
    ],
    places: [
      'ctrlProp formControlPr fmlaLink',
      'ctrlProp formControlPr fmlaRange',
      'ctrlProp formControlPr fmlaGroup',
      'ctrlProp formControlPr fmlaTxbx',
      'vml FmlaLink #',
      'vml FmlaRange #',
      'vml FmlaGroup #',
      'vml FmlaTxbx #',
      'worksheet row #',
      'worksheet col #',
      'vml Anchor #',
    ],
  },
};

/** The references of a layout: cells, ranges, sheet-qualified absolute ones. */
class At {
  constructor(readonly to: Layout) {}
  r(r: number): number {
    const at = this.to.row(r);
    if (at === null) throw new Error(`row ${r} was deleted: plant elsewhere`);
    return at;
  }
  c(c: number): number {
    const at = this.to.col(c);
    if (at === null) throw new Error(`column ${c} was deleted: plant elsewhere`);
    return at;
  }
  cell(r: number, c: number, fixed = false): string {
    const $ = fixed ? '$' : '';
    return `${$}${letters(this.c(c))}${$}${this.r(r)}`;
  }
  range(r1: number, c1: number, r2: number, c2: number, fixed = false): string {
    return `${this.cell(r1, c1, fixed)}:${this.cell(r2, c2, fixed)}`;
  }
  /** S1!$B$3, S1!$B$3:$C$4 */
  q(r1: number, c1: number, r2?: number, c2?: number): string {
    const name = /^[A-Za-z_][\w.]*$/.test(this.to.sheet) ? this.to.sheet : `'${this.to.sheet}'`;
    return `${name}!${r2 === undefined || c2 === undefined ? this.cell(r1, c1, true) : this.range(r1, c1, r2, c2, true)}`;
  }
}

function cells(to: Layout, tweak: boolean): string {
  return to.rows
    .map((r, i) => {
      const row = i + 1;
      const inner = to.columns
        .map((c, j) => {
          const ref = `${letters(j + 1)}${row}`;
          if (r === 1)
            return `<c r="${ref}" t="inlineStr"><is><t>${c === 'new' ? 'New' : `H${c}`}</t></is></c>`;
          const value =
            r === 'new' || c === 'new'
              ? 900 + row
              : c * 100 + r + (tweak && r === 7 && c === 4 ? 5000 : 0);
          return `<c r="${ref}"><v>${value}</v></c>`;
        })
        .join('');
      return `<row r="${row}">${inner}</row>`;
    })
    .join('');
}

const anchor = (at: At, from: [number, number], to: [number, number], ns: string): string =>
  `<${ns}from><xdr:col>${at.c(from[1]) - 1}</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>${at.r(from[0]) - 1}</xdr:row><xdr:rowOff>0</xdr:rowOff></${ns}from>` +
  `<${ns}to><xdr:col>${at.c(to[1]) - 1}</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>${at.r(to[0]) - 1}</xdr:row><xdr:rowOff>0</xdr:rowOff></${ns}to>`;

/** A VML anchor: left column, offset, top row, offset, right column, offset, bottom row, offset (0-based). */
const vmlAnchor = (at: At, from: [number, number], to: [number, number]): string =>
  `${at.c(from[1]) - 1}, 15, ${at.r(from[0]) - 1}, 2, ${at.c(to[1]) - 1}, 15, ${at.r(to[0]) - 1}, 16`;

/** A relationship added to a list. */
function rel(list: string[], id: string, type: string, target: string): void {
  list.push(`<Relationship Id="${id}" Type="${type}" Target="${target}"/>`);
}

/**
 * The workbook in `to`'s layout holding the groups' places. `tweak` changes
 * one value (base D6) so the file differs from the base in a cell too.
 */
export function placesBook(to: Layout, groups: readonly Group[] = GROUPS, tweak = false): Buffer {
  const at = new At(to);
  const has = (group: Group): boolean => groups.includes(group);
  const overrides: Array<[string, string]> = [
    ['xl/workbook.xml', `${CT}.spreadsheetml.sheet.main+xml`],
    ['xl/styles.xml', `${CT}.spreadsheetml.styles+xml`],
    ['xl/worksheets/sheet1.xml', `${CT}.spreadsheetml.worksheet+xml`],
    ['xl/worksheets/sheet2.xml', `${CT}.spreadsheetml.worksheet+xml`],
  ];
  const parts: RawEntry[] = [];
  const sheetRels: string[] = [];
  const workbookRels: string[] = [];
  const width = to.columns.length;
  const height = to.rows.length;
  const p = { cell: at.cell(4, 2), range: at.range(4, 2, 5, 3) };

  // the worksheet, its children in the order the schema gives
  const sheet: string[] = [`<dimension ref="A1:${letters(width)}${height}"/>`];
  sheet.push(`<sheetData>${cells(to, tweak)}</sheetData>`);
  if (has('sheet'))
    sheet.push(
      `<protectedRanges><protectedRange name="P" sqref="${p.range}"/></protectedRanges>`,
      `<scenarios current="0" sqref="${p.cell}"><scenario name="High" count="1" user="t"><inputCells r="${p.cell}" val="9"/></scenario></scenarios>`,
      `<autoFilter ref="${at.range(1, 2, 6, 3)}"><sortState ref="${at.range(2, 2, 6, 3)}"><sortCondition ref="${at.range(2, 3, 6, 3)}"/></sortState></autoFilter>`,
      `<dataConsolidate><dataRefs count="1"><dataRef ref="${p.range}" sheet="${to.sheet}"/></dataRefs></dataConsolidate>`,
      `<mergeCells count="1"><mergeCell ref="${p.range}"/></mergeCells>`,
      `<conditionalFormatting sqref="${p.range}"><cfRule type="expression" priority="1"><formula>${at.q(4, 2)}&gt;0</formula></cfRule><cfRule type="colorScale" priority="2"><colorScale><cfvo type="num" val="${at.q(5, 3)}"/><cfvo type="max"/><color rgb="FFFF0000"/><color rgb="FF00FF00"/></colorScale></cfRule></conditionalFormatting>`,
      `<dataValidations count="1"><dataValidation type="whole" operator="between" allowBlank="1" sqref="${p.range}"><formula1>${at.q(4, 2)}</formula1><formula2>${at.q(5, 3)}</formula2></dataValidation></dataValidations>`,
      `<hyperlinks><hyperlink ref="${p.cell}" location="${at.q(5, 3)}" display="go"/></hyperlinks>`,
    );
  sheet.push(
    '<pageMargins left="0.7" right="0.7" top="0.75" bottom="0.75" header="0.3" footer="0.3"/>',
  );
  if (has('sheet'))
    sheet.push(
      `<rowBreaks count="1" manualBreakCount="1"><brk id="${at.r(4)}" max="16383" man="1"/></rowBreaks>`,
      `<colBreaks count="1" manualBreakCount="1"><brk id="${at.c(3)}" max="1048575" man="1"/></colBreaks>`,
      `<cellWatches><cellWatch r="${p.cell}"/></cellWatches>`,
      `<ignoredErrors><ignoredError sqref="${p.range}" numberStoredAsText="1"/></ignoredErrors>`,
    );
  if (has('chart')) {
    sheet.push('<drawing r:id="rIdDr"/>');
    rel(sheetRels, 'rIdDr', `${R}/drawing`, '../drawings/drawing1.xml');
    overrides.push(
      ['xl/drawings/drawing1.xml', `${CT}.drawing+xml`],
      ['xl/charts/chart1.xml', `${CT}.drawingml.chart+xml`],
    );
    parts.push(
      {
        name: 'xl/drawings/drawing1.xml',
        content: `${XML}<xdr:wsDr xmlns:xdr="${XDR}" xmlns:a="${A}"><xdr:twoCellAnchor>${anchor(at, [4, 2], [6, 4], 'xdr:')}<xdr:graphicFrame macro=""><xdr:nvGraphicFramePr><xdr:cNvPr id="2" name="Chart 1"/><xdr:cNvGraphicFramePr/></xdr:nvGraphicFramePr><xdr:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/></xdr:xfrm><a:graphic><a:graphicData uri="${C}"><c:chart xmlns:c="${C}" xmlns:r="${R}" r:id="rIdC"/></a:graphicData></a:graphic></xdr:graphicFrame><xdr:clientData/></xdr:twoCellAnchor></xdr:wsDr>`,
      },
      {
        name: 'xl/drawings/_rels/drawing1.xml.rels',
        content: `${XML}<Relationships xmlns="${PR}"><Relationship Id="rIdC" Type="${R}/chart" Target="../charts/chart1.xml"/></Relationships>`,
      },
      {
        name: 'xl/charts/chart1.xml',
        content: `${XML}<c:chartSpace xmlns:c="${C}" xmlns:a="${A}" xmlns:r="${R}"><c:chart><c:plotArea><c:layout/><c:barChart><c:barDir val="col"/><c:grouping val="clustered"/><c:ser><c:idx val="0"/><c:order val="0"/><c:cat><c:numRef><c:f>${at.q(2, 2, 6, 2)}</c:f></c:numRef></c:cat><c:val><c:numRef><c:f>${at.q(2, 3, 6, 3)}</c:f></c:numRef></c:val></c:ser><c:axId val="1"/><c:axId val="2"/></c:barChart><c:catAx><c:axId val="1"/><c:scaling><c:orientation val="minMax"/></c:scaling><c:delete val="0"/><c:axPos val="b"/><c:crossAx val="2"/></c:catAx><c:valAx><c:axId val="2"/><c:scaling><c:orientation val="minMax"/></c:scaling><c:delete val="0"/><c:axPos val="l"/><c:crossAx val="1"/></c:valAx></c:plotArea></c:chart></c:chartSpace>`,
      },
    );
  }
  // notes and legacy controls share the sheet's one VML part
  const shapes: string[] = [];
  if (has('notes')) {
    shapes.push(
      `<v:shape id="_x0000_s1025" type="#_x0000_t202" style="position:absolute;visibility:hidden" fillcolor="#ffffe1"><x:ClientData ObjectType="Note"><x:MoveWithCells/><x:SizeWithCells/><x:Anchor>${vmlAnchor(at, [4, 3], [6, 5])}</x:Anchor><x:AutoFill>False</x:AutoFill><x:Row>${at.r(4) - 1}</x:Row><x:Column>${at.c(2) - 1}</x:Column></x:ClientData></v:shape>`,
    );
    rel(sheetRels, 'rIdCm', `${R}/comments`, '../comments1.xml');
    rel(
      sheetRels,
      'rIdTc',
      'http://schemas.microsoft.com/office/2017/10/relationships/threadedComment',
      '../threadedComments/threadedComment1.xml',
    );
    rel(
      workbookRels,
      'rIdPe',
      'http://schemas.microsoft.com/office/2017/10/relationships/person',
      'persons/person.xml',
    );
    overrides.push(
      ['xl/comments1.xml', `${CT}.spreadsheetml.comments+xml`],
      ['xl/threadedComments/threadedComment1.xml', 'application/vnd.ms-excel.threadedcomments+xml'],
      ['xl/persons/person.xml', 'application/vnd.ms-excel.person+xml'],
    );
    const thread = '{22222222-2222-2222-2222-222222222222}';
    parts.push(
      {
        name: 'xl/comments1.xml',
        content: `${XML}<comments xmlns="${MAIN}"><authors><author>tc=${thread}</author></authors><commentList><comment ref="${p.cell}" authorId="0"><text><t>[Threaded comment] Check this</t></text></comment></commentList></comments>`,
      },
      {
        name: 'xl/threadedComments/threadedComment1.xml',
        content: `${XML}<ThreadedComments xmlns="http://schemas.microsoft.com/office/spreadsheetml/2018/threadedcomments"><threadedComment ref="${p.cell}" dT="2024-01-01T00:00:00.00" personId="${PERSON}" id="${thread}"><text>Check this</text></threadedComment></ThreadedComments>`,
      },
      {
        name: 'xl/persons/person.xml',
        content: `${XML}<personList xmlns="http://schemas.microsoft.com/office/spreadsheetml/2018/threadedcomments"><person displayName="Tester" id="${PERSON}" userId="tester" providerId="None"/></personList>`,
      },
    );
  }
  if (has('controls')) {
    shapes.push(
      `<v:shape id="_x0000_s1026" type="#_x0000_t201" style="position:absolute"><x:ClientData ObjectType="Drop"><x:Anchor>${vmlAnchor(at, [5, 5], [6, 6])}</x:Anchor><x:FmlaLink>${at.q(4, 2)}</x:FmlaLink><x:FmlaRange>${at.q(4, 2, 5, 3)}</x:FmlaRange><x:FmlaGroup>${at.q(5, 3)}</x:FmlaGroup><x:FmlaTxbx>${at.q(5, 2)}</x:FmlaTxbx></x:ClientData></v:shape>`,
    );
    rel(sheetRels, 'rIdCp', `${R}/ctrlProp`, '../ctrlProps/ctrlProp1.xml');
    overrides.push([
      'xl/ctrlProps/ctrlProp1.xml',
      'application/vnd.ms-excel.controlproperties+xml',
    ]);
    parts.push({
      name: 'xl/ctrlProps/ctrlProp1.xml',
      content: `${XML}<formControlPr xmlns="${X14}" objectType="Drop" dropStyle="combo" fmlaLink="${at.q(4, 2)}" fmlaRange="${at.q(4, 2, 5, 3)}" fmlaGroup="${at.q(5, 3)}" fmlaTxbx="${at.q(5, 2)}"/>`,
    });
  }
  if (shapes.length) {
    sheet.push('<legacyDrawing r:id="rIdVml"/>');
    rel(sheetRels, 'rIdVml', `${R}/vmlDrawing`, '../drawings/vmlDrawing1.vml');
    parts.push({
      name: 'xl/drawings/vmlDrawing1.vml',
      content: `<xml xmlns:v="urn:schemas-microsoft-com:vml" xmlns:o="urn:schemas-microsoft-com:office:office" xmlns:x="urn:schemas-microsoft-com:office:excel"><v:shapetype id="_x0000_t202" coordsize="21600,21600" o:spt="202" path="m,l,21600r21600,l21600,xe"><v:stroke joinstyle="miter"/><v:path gradientshapeok="t" o:connecttype="rect"/></v:shapetype><v:shapetype id="_x0000_t201" coordsize="21600,21600" o:spt="201" path="m,l,21600r21600,l21600,xe"><v:stroke joinstyle="miter"/><v:path shadowok="f" o:extrusionok="f" strokeok="f" fillok="f" o:connecttype="rect"/></v:shapetype>${shapes.join('')}</xml>`,
    });
  }
  if (has('controls'))
    sheet.push(
      `<controls><control shapeId="1026" r:id="rIdCp" name="Drop Down 1"><controlPr defaultSize="0" autoLine="0" autoPict="0"><anchor moveWithCells="1">${anchor(at, [5, 5], [6, 6], '')}</anchor></controlPr></control></controls>`,
    );
  if (has('table')) {
    sheet.push('<tableParts count="1"><tablePart r:id="rIdT"/></tableParts>');
    rel(sheetRels, 'rIdT', `${R}/table`, '../tables/table1.xml');
    overrides.push(['xl/tables/table1.xml', `${CT}.spreadsheetml.table+xml`]);
    parts.push({
      name: 'xl/tables/table1.xml',
      content: `${XML}<table xmlns="${MAIN}" id="1" name="T1" displayName="T1" ref="${at.range(1, 5, 5, 6)}" totalsRowShown="0"><autoFilter ref="${at.range(1, 5, 5, 6)}"/><sortState ref="${at.range(2, 5, 5, 6)}"><sortCondition ref="${at.range(2, 6, 5, 6)}"/></sortState><tableColumns count="2"><tableColumn id="1" name="H5" totalsRowFunction="custom"><totalsRowFormula>SUM(${at.q(4, 2, 5, 3)})</totalsRowFormula></tableColumn><tableColumn id="2" name="H6"><calculatedColumnFormula>${at.q(4, 2)}*2</calculatedColumnFormula></tableColumn></tableColumns><tableStyleInfo name="TableStyleMedium2" showFirstColumn="0" showLastColumn="0" showRowStripes="1" showColumnStripes="0"/></table>`,
    });
  }
  if (has('sheet'))
    sheet.push(
      `<extLst><ext uri="{78C0D931-6437-407d-A8EE-F0AAD7539E65}" xmlns:x14="${X14}"><x14:conditionalFormattings><x14:conditionalFormatting xmlns:xm="${XM}"><x14:cfRule type="expression" priority="3" id="{00000000-0000-0000-0000-000000000001}"><xm:f>${at.q(4, 2)}&gt;1</xm:f><x14:dxf/></x14:cfRule><xm:sqref>${p.range}</xm:sqref></x14:conditionalFormatting></x14:conditionalFormattings></ext><ext uri="{05C60535-1F16-4fd2-B633-F4F36F0B64E0}" xmlns:x14="${X14}"><x14:sparklineGroups xmlns:xm="${XM}"><x14:sparklineGroup><x14:sparklines><x14:sparkline><xm:f>${at.q(2, 2, 2, 3)}</xm:f><xm:sqref>${at.cell(2, 4)}</xm:sqref></x14:sparkline></x14:sparklines></x14:sparklineGroup></x14:sparklineGroups></ext></extLst>`,
    );

  // the pivot table, placed on S1, reading S1
  let pivotCaches = '';
  if (has('pivot')) {
    rel(sheetRels, 'rIdPt', `${R}/pivotTable`, '../pivotTables/pivotTable1.xml');
    rel(workbookRels, 'rIdPc', `${R}/pivotCacheDefinition`, 'pivotCache/pivotCacheDefinition1.xml');
    overrides.push(
      ['xl/pivotTables/pivotTable1.xml', `${CT}.spreadsheetml.pivotTable+xml`],
      ['xl/pivotCache/pivotCacheDefinition1.xml', `${CT}.spreadsheetml.pivotCacheDefinition+xml`],
    );
    pivotCaches = '<pivotCaches><pivotCache cacheId="1" r:id="rIdPc"/></pivotCaches>';
    parts.push(
      {
        name: 'xl/pivotTables/pivotTable1.xml',
        content: `${XML}<pivotTableDefinition xmlns="${MAIN}" name="PivotTable1" cacheId="1" dataCaption="Values" updatedVersion="6" minRefreshableVersion="3" createdVersion="6"><location ref="${at.range(5, 7, 7, 7)}" firstHeaderRow="1" firstDataRow="1" firstDataCol="0"/><pivotFields count="2"><pivotField showAll="0"/><pivotField showAll="0"/></pivotFields></pivotTableDefinition>`,
      },
      {
        name: 'xl/pivotTables/_rels/pivotTable1.xml.rels',
        content: `${XML}<Relationships xmlns="${PR}"><Relationship Id="rId1" Type="${R}/pivotCacheDefinition" Target="../pivotCache/pivotCacheDefinition1.xml"/></Relationships>`,
      },
      {
        name: 'xl/pivotCache/pivotCacheDefinition1.xml',
        content: `${XML}<pivotCacheDefinition xmlns="${MAIN}" xmlns:r="${R}" saveData="0" refreshOnLoad="1" createdVersion="6" refreshedVersion="6" minRefreshableVersion="3" recordCount="0"><cacheSource type="worksheet"><worksheetSource ref="${at.range(1, 2, 6, 3)}" sheet="${to.sheet}"/></cacheSource><cacheFields count="2"><cacheField name="H2" numFmtId="0"><sharedItems/></cacheField><cacheField name="H3" numFmtId="0"><sharedItems/></cacheField></cacheFields></pivotCacheDefinition>`,
      },
    );
  }
  const names = has('names')
    ? `<definedNames><definedName name="Pick">${at.q(4, 2, 5, 3)}</definedName></definedNames>`
    : '';
  const list = (items: string[]): string =>
    `${XML}<Relationships xmlns="${PR}">${items.join('')}</Relationships>`;
  if (sheetRels.length)
    parts.push({ name: 'xl/worksheets/_rels/sheet1.xml.rels', content: list(sheetRels) });
  return buildZip([
    {
      name: '[Content_Types].xml',
      content: `${XML}<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Default Extension="vml" ContentType="${CT}.vmlDrawing"/>${overrides
        .map(([part, type]) => `<Override PartName="/${part}" ContentType="${type}"/>`)
        .join('')}</Types>`,
    },
    {
      name: '_rels/.rels',
      content: list([
        `<Relationship Id="rId1" Type="${R}/officeDocument" Target="xl/workbook.xml"/>`,
      ]),
    },
    {
      name: 'xl/workbook.xml',
      content: `${XML}<workbook xmlns="${MAIN}" xmlns:r="${R}"><bookViews><workbookView activeTab="0"/></bookViews><sheets><sheet name="${to.sheet}" sheetId="1" r:id="rId1"/><sheet name="S2" sheetId="2" r:id="rId2"/></sheets>${names}<calcPr calcId="191029"/>${pivotCaches}</workbook>`,
    },
    {
      name: 'xl/_rels/workbook.xml.rels',
      content: list([
        `<Relationship Id="rId1" Type="${R}/worksheet" Target="worksheets/sheet1.xml"/>`,
        `<Relationship Id="rId2" Type="${R}/worksheet" Target="worksheets/sheet2.xml"/>`,
        `<Relationship Id="rIdStyles" Type="${R}/styles" Target="styles.xml"/>`,
        ...workbookRels,
      ]),
    },
    {
      name: 'xl/styles.xml',
      content: `${XML}<styleSheet xmlns="${MAIN}"><fonts count="1"><font><sz val="11"/><name val="Calibri"/></font></fonts><fills count="2"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill></fills><borders count="1"><border><left/><right/><top/><bottom/><diagonal/></border></borders><cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs><cellXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/></cellXfs><dxfs count="0"/></styleSheet>`,
    },
    {
      name: 'xl/worksheets/sheet1.xml',
      content: `${XML}<worksheet xmlns="${MAIN}" xmlns:r="${R}" xmlns:xdr="${XDR}" xmlns:x14="${X14}" xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006">${sheet.join('')}</worksheet>`,
    },
    {
      name: 'xl/worksheets/sheet2.xml',
      content: `${XML}<worksheet xmlns="${MAIN}"><sheetData><row r="1"><c r="A1"><v>1</v></c></row></sheetData></worksheet>`,
    },
    ...parts,
  ]);
}

/** A place's values in a part: the attribute's, or the element's text ('#'). */
export function placeValues(xml: string, element: string, attribute: string): string[] {
  const out: string[] = [];
  const open = new RegExp(`<(?:[\\w.-]+:)?${element}(?=[\\s/>])([^>]*?)(/?)>`, 'g');
  for (const match of xml.matchAll(open)) {
    if (attribute === '#') {
      if (match[2]) continue;
      const rest = xml.slice((match.index ?? 0) + match[0].length);
      const text = /^([^<]*)<\//.exec(rest);
      if (text) out.push(text[1]);
      continue;
    }
    const value = new RegExp(`\\s(?:[\\w.-]+:)?${attribute}="([^"]*)"`).exec(match[1]);
    if (value) out.push(value[1]);
  }
  // a sheet name is quoted or not as the writer likes: S1!A1 and 'S1'!A1 are one reference
  return out.map((value) => value.replace(/'([^'!]+)'!/g, '$1!').replace(/&gt;/g, '>')).toSorted();
}
