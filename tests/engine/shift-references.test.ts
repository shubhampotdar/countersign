/**
 * References the row shift did not know (the fifth review's s01, s02): a
 * form control's linked cell and input range, in its properties part or a
 * legacy control's drawing; a what-if scenario's input cells; a sheet
 * filter's sort; a data consolidation's sources; the newer chart kinds Excel
 * stores as chartEx parts; and a table's sort when a row joins the table at
 * its totals row. Each moves with a row inserted on the sheet it points at.
 * (A sheet named S2 is written quoted, as Excel writes it: S2 is also a cell.)
 */
import JSZip from 'jszip';
import { describe, expect, it } from 'vitest';
import { applyEditsDetailed } from '../../src/engine/xlsx/write';
import { workbookParts } from './builders/packages';
import { tableBook } from './builders/table-book';
import { buildZip, type RawEntry } from './builders/zip';
import { must } from '../helpers';

const CELLS =
  '<sheetData>' +
  [1, 2, 3, 4, 5]
    .map((r) => `<row r="${r}"><c r="A${r}"><v>${r}</v></c><c r="B${r}"><v>${r * 10}</v></c></row>`)
    .join('') +
  '</sheetData>';
const REL = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const worksheet = (inner: string): string =>
  `<?xml version="1.0" encoding="UTF-8"?><worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="${REL}">${inner}</worksheet>`;
const rels = (entries: Array<[id: string, type: string, target: string]>): string =>
  `<?xml version="1.0" encoding="UTF-8"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">${entries
    .map(
      ([id, type, target]) => `<Relationship Id="${id}" Type="${REL}/${type}" Target="${target}"/>`,
    )
    .join('')}</Relationships>`;
const CONTROL_PROPS = (attributes: string) =>
  `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><formControlPr xmlns="http://schemas.microsoft.com/office/spreadsheetml/2009/9/main" objectType="Drop" ${attributes}/>`;
const VML_CONTROL = (link: string) =>
  `<xml xmlns:v="urn:schemas-microsoft-com:vml" xmlns:o="urn:schemas-microsoft-com:office:office" xmlns:x="urn:schemas-microsoft-com:office:excel"><v:shape id="_x0000_s1025" type="#_x0000_t201"><x:ClientData ObjectType="Checkbox"><x:Anchor>1, 0, 1, 0, 2, 0, 2, 0</x:Anchor><x:FmlaLink>${link}</x:FmlaLink></x:ClientData></v:shape></xml>`;
const CHART_EX =
  '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><cx:chartSpace xmlns:cx="http://schemas.microsoft.com/office/drawing/2014/chartex"><cx:chartData><cx:data id="0"><cx:strDim type="cat"><cx:f>S2!$A$2:$A$5</cx:f></cx:strDim><cx:numDim type="val"><cx:f>S2!$B$2:$B$5</cx:f></cx:numDim></cx:data></cx:chartData></cx:chartSpace>';

/**
 * S1 (a form) and S2 (the lists it points at): a combo box on each sheet, a
 * legacy check box on S1, a consolidation on S1 from S2, a scenario and a
 * sorted filter on S2, a chartEx part over S2.
 */
function book(): Buffer {
  const parts: RawEntry[] = workbookParts([
    worksheet(
      `${CELLS}<dataConsolidate><dataRefs count="1"><dataRef ref="A1:A5" sheet="S2"/></dataRefs></dataConsolidate><legacyDrawing r:id="rV"/><controls><control shapeId="1025" r:id="rC" name="Drop Down 1"/></controls>`,
    ),
    worksheet(
      `${CELLS}<scenarios current="0" sqref="A4"><scenario name="High" count="1" user="t"><inputCells r="A4" val="9"/></scenario></scenarios><autoFilter ref="A1:B5"><sortState ref="A2:B5"><sortCondition ref="B2:B5"/></sortState></autoFilter><controls><control shapeId="1026" r:id="rC" name="Drop Down 2"/></controls>`,
    ),
  ]);
  const types = must(
    parts.find((part) => part.name === '[Content_Types].xml'),
    'the content types',
  );
  types.content = String(types.content).replace(
    '</Types>',
    '<Default Extension="vml" ContentType="application/vnd.openxmlformats-officedocument.vmlDrawing"/>' +
      '<Override PartName="/xl/ctrlProps/ctrlProp1.xml" ContentType="application/vnd.ms-excel.controlproperties+xml"/>' +
      '<Override PartName="/xl/ctrlProps/ctrlProp2.xml" ContentType="application/vnd.ms-excel.controlproperties+xml"/>' +
      '<Override PartName="/xl/charts/chartEx1.xml" ContentType="application/vnd.ms-office.chartex+xml"/></Types>',
  );
  parts.push(
    {
      name: 'xl/worksheets/_rels/sheet1.xml.rels',
      content: rels([
        ['rV', 'vmlDrawing', '../drawings/vmlDrawing1.vml'],
        ['rC', 'ctrlProp', '../ctrlProps/ctrlProp1.xml'],
      ]),
    },
    {
      name: 'xl/worksheets/_rels/sheet2.xml.rels',
      content: rels([['rC', 'ctrlProp', '../ctrlProps/ctrlProp2.xml']]),
    },
    { name: 'xl/drawings/vmlDrawing1.vml', content: VML_CONTROL('S2!$B$3') },
    {
      name: 'xl/ctrlProps/ctrlProp1.xml',
      content: CONTROL_PROPS('fmlaLink="S2!$B$3" fmlaRange="S2!$A$1:$A$5"'),
    },
    {
      name: 'xl/ctrlProps/ctrlProp2.xml',
      content: CONTROL_PROPS('fmlaLink="$C$1" fmlaRange="$A$1:$A$5"'),
    },
    { name: 'xl/charts/chartEx1.xml', content: CHART_EX },
  );
  return buildZip(parts);
}

async function partsAfter(
  file: Buffer,
  sheet: string,
  row: number,
): Promise<Record<string, string>> {
  const out = await applyEditsDetailed(file, [{ kind: 'insertRow', sheet, row }]);
  expect(out.writer).toBe('patch');
  const zip = await JSZip.loadAsync(out.buffer);
  const texts: Record<string, string> = {};
  for (const name of Object.keys(zip.files))
    texts[name] = await must(zip.file(name), name).async('string');
  return texts;
}

describe('a row inserted at the top of S2 moves what points at it', () => {
  const after = partsAfter(book(), 'S2', 1);

  it('a form control’s linked cell and list range, on another sheet and on its own', async () => {
    const parts = await after;
    expect(parts['xl/ctrlProps/ctrlProp1.xml']).toContain(
      'fmlaLink="\'S2\'!$B$4" fmlaRange="\'S2\'!$A$2:$A$6"',
    );
    expect(parts['xl/ctrlProps/ctrlProp2.xml']).toContain('fmlaLink="$C$2" fmlaRange="$A$2:$A$6"');
  });

  it('a legacy check box’s linked cell', async () => {
    expect((await after)['xl/drawings/vmlDrawing1.vml']).toContain(
      "<x:FmlaLink>'S2'!$B$4</x:FmlaLink>",
    );
  });

  it('a scenario’s input cells, the sheet filter’s sort and a consolidation’s source', async () => {
    const parts = await after;
    expect(parts['xl/worksheets/sheet2.xml']).toContain('<scenarios current="0" sqref="A5">');
    expect(parts['xl/worksheets/sheet2.xml']).toContain('<inputCells r="A5" val="9"/>');
    expect(parts['xl/worksheets/sheet2.xml']).toContain(
      '<sortState ref="A3:B6"><sortCondition ref="B3:B6"/>',
    );
    expect(parts['xl/worksheets/sheet1.xml']).toContain('<dataRef ref="A2:A6" sheet="S2"/>');
  });

  it('a chartEx chart’s series', async () => {
    const chart = (await after)['xl/charts/chartEx1.xml'];
    expect(chart).toContain("<cx:f>'S2'!$A$3:$A$6</cx:f>");
    expect(chart).toContain("<cx:f>'S2'!$B$3:$B$6</cx:f>");
  });
});

describe('a table sorted over every data row', () => {
  it('keeps its sort over every data row when a row joins it at the totals row', async () => {
    const parts = await partsAfter(tableBook({ sorted: true }), 'S1', 5);
    const table = parts['xl/tables/table1.xml'];
    expect(table).toContain('ref="A1:B6"');
    expect(table).toContain('<sortState ref="A2:B5"><sortCondition ref="B2:B5"/>');
  });
});
