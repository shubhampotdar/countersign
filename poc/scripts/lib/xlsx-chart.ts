/**
 * Adds a native Excel column chart to an existing .xlsx package by writing the
 * DrawingML parts directly (ExcelJS cannot create charts). Used by the seed
 * model and by the lossless-writer tests.
 */
import JSZip from 'jszip';

export interface ChartSpec {
  sheet: string;
  title: string;
  /** e.g. "'Cash Flow'!$B$3:$F$3" */
  categories: string;
  series: Array<{ name: string; values: string }>;
  /** zero-based anchor cells */
  from: { col: number; row: number };
  to: { col: number; row: number };
  numFmt?: string;
}

const XML_DECLARATION = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n';
const NS_CHART = 'http://schemas.openxmlformats.org/drawingml/2006/chart';
const NS_DRAWING_MAIN = 'http://schemas.openxmlformats.org/drawingml/2006/main';
const NS_SPREADSHEET_DRAWING =
  'http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing';
const NS_RELATIONSHIPS = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const NS_PACKAGE_RELATIONSHIPS = 'http://schemas.openxmlformats.org/package/2006/relationships';
const CATEGORY_AXIS_ID = '50010001';
const VALUE_AXIS_ID = '50010002';

/**
 * The elements a worksheet may have after `<drawing>`. The schema fixes the order of a
 * worksheet's children, so the drawing goes before the first of these present.
 */
const AFTER_DRAWING = [
  '<legacyDrawing',
  '<legacyDrawingHF',
  '<picture',
  '<oleObjects',
  '<controls',
  '<webPublishItems',
  '<tableParts',
  '<extLst',
  '</worksheet>',
];

function escapeXml(text: string): string {
  return text
    .replace(/&/g, '&amp;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;')
    .replace(/"/g, '&quot;');
}

async function readPart(zip: JSZip, partPath: string): Promise<string> {
  const part = zip.file(partPath);
  if (!part) throw new Error(`The package has no ${partPath}`);
  return part.async('string');
}

/** The first group of `pattern` in `text`. */
function capture(pattern: RegExp, text: string, what: string): string {
  const match = pattern.exec(text);
  if (!match) throw new Error(`No ${what} in ${text}`);
  return match[1];
}

/** The path inside the package of the worksheet named `sheet`, e.g. xl/worksheets/sheet3.xml. */
async function worksheetPath(zip: JSZip, sheet: string): Promise<string> {
  const workbook = await readPart(zip, 'xl/workbook.xml');
  const workbookRels = await readPart(zip, 'xl/_rels/workbook.xml.rels');
  const sheetTag = [...workbook.matchAll(/<sheet\b[^>]*>/g)]
    .map((match) => match[0])
    .find((tag) => tag.includes(`name="${escapeXml(sheet)}"`));
  if (!sheetTag) throw new Error(`No sheet ${sheet}`);
  const relationshipId = capture(/r:id="([^"]+)"/, sheetTag, 'relationship id');
  const relationshipTag = [...workbookRels.matchAll(/<Relationship\b[^>]*>/g)]
    .map((match) => match[0])
    .find((tag) => tag.includes(`Id="${relationshipId}"`));
  if (!relationshipTag) throw new Error(`No relationship ${relationshipId} for sheet ${sheet}`);
  const target = capture(/Target="([^"]+)"/, relationshipTag, 'target');
  return `xl/${target.replace(/^\/?xl\//, '')}`;
}

function chartXml(spec: ChartSpec): string {
  const series = spec.series
    .map((s, i) =>
      [
        `<c:ser><c:idx val="${i}"/><c:order val="${i}"/>`,
        `<c:tx><c:v>${escapeXml(s.name)}</c:v></c:tx><c:invertIfNegative val="0"/>`,
        `<c:cat><c:numRef><c:f>${escapeXml(spec.categories)}</c:f></c:numRef></c:cat>`,
        `<c:val><c:numRef><c:f>${escapeXml(s.values)}</c:f></c:numRef></c:val></c:ser>`,
      ].join(''),
    )
    .join('');
  const title = [
    '<c:title><c:tx><c:rich><a:bodyPr/><a:lstStyle/>',
    '<a:p><a:pPr><a:defRPr sz="1200" b="1"/></a:pPr>',
    `<a:r><a:rPr lang="en-US" sz="1200" b="1"/><a:t>${escapeXml(spec.title)}</a:t></a:r></a:p>`,
    '</c:rich></c:tx><c:overlay val="0"/></c:title>',
  ].join('');
  const bars = [
    '<c:barChart><c:barDir val="col"/><c:grouping val="clustered"/><c:varyColors val="0"/>',
    series,
    `<c:gapWidth val="80"/><c:axId val="${CATEGORY_AXIS_ID}"/><c:axId val="${VALUE_AXIS_ID}"/>`,
    '</c:barChart>',
  ].join('');
  const categoryAxis = [
    `<c:catAx><c:axId val="${CATEGORY_AXIS_ID}"/>`,
    '<c:scaling><c:orientation val="minMax"/></c:scaling><c:delete val="0"/><c:axPos val="b"/>',
    '<c:numFmt formatCode="General" sourceLinked="1"/>',
    '<c:majorTickMark val="none"/><c:minorTickMark val="none"/><c:tickLblPos val="nextTo"/>',
    `<c:crossAx val="${VALUE_AXIS_ID}"/><c:crosses val="autoZero"/>`,
    '<c:auto val="1"/><c:lblAlgn val="ctr"/><c:lblOffset val="100"/><c:noMultiLvlLbl val="0"/>',
    '</c:catAx>',
  ].join('');
  const valueAxis = [
    `<c:valAx><c:axId val="${VALUE_AXIS_ID}"/>`,
    '<c:scaling><c:orientation val="minMax"/></c:scaling><c:delete val="0"/><c:axPos val="l"/>',
    '<c:majorGridlines/>',
    `<c:numFmt formatCode="${escapeXml(spec.numFmt ?? 'General')}" sourceLinked="0"/>`,
    '<c:majorTickMark val="none"/><c:minorTickMark val="none"/><c:tickLblPos val="nextTo"/>',
    `<c:crossAx val="${CATEGORY_AXIS_ID}"/><c:crosses val="autoZero"/>`,
    '<c:crossBetween val="between"/></c:valAx>',
  ].join('');
  return [
    XML_DECLARATION,
    `<c:chartSpace xmlns:c="${NS_CHART}" xmlns:a="${NS_DRAWING_MAIN}" xmlns:r="${NS_RELATIONSHIPS}">`,
    '<c:roundedCorners val="0"/><c:chart>',
    title,
    '<c:autoTitleDeleted val="0"/>',
    `<c:plotArea><c:layout/>${bars}${categoryAxis}${valueAxis}</c:plotArea>`,
    '<c:legend><c:legendPos val="b"/><c:overlay val="0"/></c:legend>',
    '<c:plotVisOnly val="1"/><c:dispBlanksAs val="gap"/></c:chart></c:chartSpace>',
  ].join('');
}

/** One corner of the cell range a drawing spans. */
function anchorCorner(tag: 'from' | 'to', at: { col: number; row: number }): string {
  return (
    `<xdr:${tag}><xdr:col>${at.col}</xdr:col><xdr:colOff>0</xdr:colOff>` +
    `<xdr:row>${at.row}</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:${tag}>`
  );
}

/** The drawing that places chart number `n` between two cells. */
function drawingXml(spec: ChartSpec, n: number): string {
  return [
    XML_DECLARATION,
    `<xdr:wsDr xmlns:xdr="${NS_SPREADSHEET_DRAWING}" xmlns:a="${NS_DRAWING_MAIN}">`,
    '<xdr:twoCellAnchor editAs="oneCell">',
    anchorCorner('from', spec.from),
    anchorCorner('to', spec.to),
    '<xdr:graphicFrame macro="">',
    `<xdr:nvGraphicFramePr><xdr:cNvPr id="${n + 1}" name="Chart ${n}"/><xdr:cNvGraphicFramePr/></xdr:nvGraphicFramePr>`,
    '<xdr:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/></xdr:xfrm>',
    `<a:graphic><a:graphicData uri="${NS_CHART}">`,
    `<c:chart xmlns:c="${NS_CHART}" xmlns:r="${NS_RELATIONSHIPS}" r:id="rId1"/>`,
    '</a:graphicData></a:graphic></xdr:graphicFrame><xdr:clientData/></xdr:twoCellAnchor></xdr:wsDr>',
  ].join('');
}

function relationshipXml(id: string, type: 'chart' | 'drawing', target: string): string {
  return `<Relationship Id="${id}" Type="${NS_RELATIONSHIPS}/${type}" Target="${target}"/>`;
}

export async function addChartToXlsx(buf: Buffer, spec: ChartSpec): Promise<Buffer> {
  const zip = await JSZip.loadAsync(buf);
  const sheetPath = await worksheetPath(zip, spec.sheet);
  const sheetFile = sheetPath.slice(sheetPath.lastIndexOf('/') + 1);
  const existingCharts = Object.keys(zip.files).filter((name) =>
    /^xl\/charts\/chart\d+\.xml$/.test(name),
  );
  const n = existingCharts.length + 1;

  zip.file(`xl/charts/chart${n}.xml`, chartXml(spec));
  zip.file(`xl/drawings/drawing${n}.xml`, drawingXml(spec, n));
  zip.file(
    `xl/drawings/_rels/drawing${n}.xml.rels`,
    `${XML_DECLARATION}<Relationships xmlns="${NS_PACKAGE_RELATIONSHIPS}">` +
      relationshipXml('rId1', 'chart', `../charts/chart${n}.xml`) +
      '</Relationships>',
  );

  // the sheet refers to the drawing through its own relationships part
  const relsPath = `xl/worksheets/_rels/${sheetFile}.rels`;
  const emptyRels = `${XML_DECLARATION}<Relationships xmlns="${NS_PACKAGE_RELATIONSHIPS}"></Relationships>`;
  const sheetRels = (await zip.file(relsPath)?.async('string')) ?? emptyRels;
  const drawingRelationshipId = `rIdCsDrawing${n}`;
  const drawingRelationship = relationshipXml(
    drawingRelationshipId,
    'drawing',
    `../drawings/drawing${n}.xml`,
  );
  zip.file(
    relsPath,
    sheetRels.replace('</Relationships>', `${drawingRelationship}</Relationships>`),
  );

  let sheet = await readPart(zip, sheetPath);
  // the r: prefix is declared on the root element, within its first few hundred characters
  if (!/xmlns:r=/.test(sheet.slice(0, 600))) {
    sheet = sheet.replace(/<worksheet\b/, `<worksheet xmlns:r="${NS_RELATIONSHIPS}"`);
  }
  const insertAt = Math.min(
    ...AFTER_DRAWING.map((tag) => sheet.indexOf(tag)).filter((index) => index >= 0),
  );
  const drawingElement = `<drawing r:id="${drawingRelationshipId}"/>`;
  zip.file(sheetPath, sheet.slice(0, insertAt) + drawingElement + sheet.slice(insertAt));

  const contentTypes = await readPart(zip, '[Content_Types].xml');
  const overrides = [
    `<Override PartName="/xl/charts/chart${n}.xml" ContentType="application/vnd.openxmlformats-officedocument.drawingml.chart+xml"/>`,
    `<Override PartName="/xl/drawings/drawing${n}.xml" ContentType="application/vnd.openxmlformats-officedocument.drawing+xml"/>`,
  ].join('');
  zip.file('[Content_Types].xml', contentTypes.replace('</Types>', `${overrides}</Types>`));
  return zip.generateAsync({ type: 'nodebuffer', compression: 'DEFLATE' });
}
