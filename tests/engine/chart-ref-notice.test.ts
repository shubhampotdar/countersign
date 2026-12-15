/**
 * A chart, a sparkline or a pivot table's source left reading cells the
 * other side deleted shows #REF!, and the merge says so, as it does for a
 * name, a formula or a rule (the thirteenth review, G). Until then a chart
 * Main added over a column the draft deleted became #REF! silently.
 */
import JSZip from 'jszip';
import { describe, expect, it } from 'vitest';
import { validatePackage } from '../../src/engine/common/validate';
import { xlsxEngine } from '../../src/engine/xlsx/engine';
import { tableBook, withColumnDeleted } from './builders/table-book';

const XML = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>';
const PR = 'http://schemas.openxmlformats.org/package/2006/relationships';
const R = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';

/** The workbook with a column chart beside the table, its values `ref`. */
async function withChart(file: Buffer, ref: string): Promise<Buffer> {
  const zip = await JSZip.loadAsync(file);
  const read = async (name: string) => (await zip.file(name)?.async('string')) ?? '';
  zip.file(
    '[Content_Types].xml',
    (await read('[Content_Types].xml')).replace(
      '</Types>',
      '<Override PartName="/xl/drawings/drawing1.xml" ContentType="application/vnd.openxmlformats-officedocument.drawing+xml"/><Override PartName="/xl/charts/chart1.xml" ContentType="application/vnd.openxmlformats-officedocument.drawingml.chart+xml"/></Types>',
    ),
  );
  zip.file(
    'xl/worksheets/sheet1.xml',
    (await read('xl/worksheets/sheet1.xml')).replace(
      '<tableParts',
      '<drawing r:id="rD"/><tableParts',
    ),
  );
  zip.file(
    'xl/worksheets/_rels/sheet1.xml.rels',
    (await read('xl/worksheets/_rels/sheet1.xml.rels')).replace(
      '</Relationships>',
      `<Relationship Id="rD" Type="${R}/drawing" Target="../drawings/drawing1.xml"/></Relationships>`,
    ),
  );
  zip.file(
    'xl/drawings/drawing1.xml',
    `${XML}<xdr:wsDr xmlns:xdr="http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><xdr:twoCellAnchor><xdr:from><xdr:col>6</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>1</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:from><xdr:to><xdr:col>12</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>15</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:to><xdr:graphicFrame macro=""><xdr:nvGraphicFramePr><xdr:cNvPr id="2" name="Chart 1"/><xdr:cNvGraphicFramePr/></xdr:nvGraphicFramePr><xdr:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/></xdr:xfrm><a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/chart"><c:chart xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart" xmlns:r="${R}" r:id="rC"/></a:graphicData></a:graphic></xdr:graphicFrame><xdr:clientData/></xdr:twoCellAnchor></xdr:wsDr>`,
  );
  zip.file(
    'xl/drawings/_rels/drawing1.xml.rels',
    `${XML}<Relationships xmlns="${PR}"><Relationship Id="rC" Type="${R}/chart" Target="../charts/chart1.xml"/></Relationships>`,
  );
  zip.file(
    'xl/charts/chart1.xml',
    `${XML}<c:chartSpace xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="${R}"><c:chart><c:plotArea><c:layout/><c:barChart><c:barDir val="col"/><c:grouping val="clustered"/><c:ser><c:idx val="0"/><c:order val="0"/><c:cat><c:strRef><c:f>S1!$A$2:$A$4</c:f></c:strRef></c:cat><c:val><c:numRef><c:f>${ref}</c:f></c:numRef></c:val></c:ser><c:axId val="1"/><c:axId val="2"/></c:barChart><c:catAx><c:axId val="1"/><c:scaling><c:orientation val="minMax"/></c:scaling><c:delete val="0"/><c:axPos val="b"/><c:crossAx val="2"/></c:catAx><c:valAx><c:axId val="2"/><c:scaling><c:orientation val="minMax"/></c:scaling><c:delete val="0"/><c:axPos val="l"/><c:crossAx val="1"/></c:valAx></c:plotArea></c:chart></c:chartSpace>`,
  );
  return zip.generateAsync({ type: 'nodebuffer' });
}

describe('a chart left reading deleted cells', () => {
  it('Main adds a chart over a column the draft deletes: the merge says the chart shows #REF!', async () => {
    const base = tableBook({ note: 'base', extraColumn: 'Extra' });
    const main = await withChart(tableBook({ note: 'main', extraColumn: 'Extra' }), 'S1!$C$2:$C$4');
    const draft = await withColumnDeleted(base, 'C');
    const [b, m, d] = await Promise.all([base, main, draft].map((file) => xlsxEngine.parse(file)));
    const result = xlsxEngine.merge(b, m, d, {});
    const written = await result.write({ base, main, branch: draft });
    const chart =
      (await (
        await JSZip.loadAsync(written.buffer)
      )
        .file('xl/charts/chart1.xml')
        ?.async('string')) ?? '';
    expect(chart).toContain('#REF!');
    expect(written.notices ?? []).toContainEqual(
      expect.stringMatching(/1 chart .*refers to cells that were deleted, and shows #REF!/),
    );
  });

  it('the check finds #REF! in a chart, a sparkline and a pivot table’s source, each by what it is', async () => {
    const book = await withChart(tableBook(), '#REF!');
    const zip = await JSZip.loadAsync(book);
    const sheet = (await zip.file('xl/worksheets/sheet1.xml')?.async('string')) ?? '';
    zip.file(
      'xl/worksheets/sheet1.xml',
      sheet.replace(
        '</worksheet>',
        '<extLst><ext uri="{05C60535-1F16-4fd2-B633-F4F36F0B64E0}" xmlns:x14="http://schemas.microsoft.com/office/spreadsheetml/2009/9/main"><x14:sparklineGroups xmlns:xm="http://schemas.microsoft.com/office/excel/2006/main"><x14:sparklineGroup><x14:sparklines><x14:sparkline><xm:f>#REF!</xm:f><xm:sqref>H2</xm:sqref></x14:sparkline></x14:sparklines></x14:sparklineGroup></x14:sparklineGroups></ext></extLst></worksheet>',
      ),
    );
    zip.file(
      'xl/pivotCache/pivotCacheDefinition1.xml',
      `${XML}<pivotCacheDefinition xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><cacheSource type="worksheet"><worksheetSource ref="#REF!" sheet="S1"/></cacheSource></pivotCacheDefinition>`,
    );
    const problems = validatePackage(await zip.generateAsync({ type: 'nodebuffer' }));
    const refs = problems.filter((problem) => problem.kind === 'ref');
    expect(refs.map((problem) => problem.item).toSorted()).toEqual(['chart', 'pivot', 'sparkline']);
  });
});
